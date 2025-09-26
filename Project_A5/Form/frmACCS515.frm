VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS515 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "s"
   ClientHeight    =   7260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11790
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11790
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   18
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelApprove 
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Left            =   1380
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSendBack 
      Caption         =   "ส่งกลับ"
      Height          =   375
      Left            =   2775
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   19
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   20
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6680
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         ForeColor       =   &H00400000&
         Height          =   1110
         Left            =   150
         TabIndex        =   48
         Top             =   180
         Width           =   11370
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   340
            Left            =   9630
            TabIndex        =   6
            Top             =   600
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   340
            Left            =   9630
            TabIndex        =   5
            Top             =   210
            Width           =   1335
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1650
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   660
            Width           =   1905
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Left            =   4680
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   270
            Width           =   1635
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   320
            Left            =   5460
            TabIndex        =   4
            Top             =   660
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1650
            TabIndex        =   0
            Top             =   270
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
            MaxValue        =   9999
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   5865
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   660
            Width           =   3585
            _ExtentX        =   6324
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
         Begin MSMask.MaskEdBox MskOrgCode 
            Height          =   315
            Left            =   4680
            TabIndex        =   3
            Top             =   660
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะการตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   195
            TabIndex        =   53
            Top             =   705
            Width           =   1395
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เดือนที่ปิดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3600
            TabIndex        =   52
            Top             =   285
            Width           =   1050
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   720
            TabIndex        =   51
            Top             =   315
            Width           =   870
         End
         Begin VB.Label lblOwner 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3960
            TabIndex        =   50
            Top             =   705
            Width           =   690
         End
      End
      Begin VB.CheckBox ChkAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   240
         Left            =   360
         TabIndex        =   10
         Top             =   1350
         Width           =   1185
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   22
         Top             =   6180
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   27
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
            TabIndex        =   28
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   26
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   25
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   24
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   23
            Top             =   120
            Width           =   435
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2745
         Left            =   150
         TabIndex        =   11
         Top             =   1605
         Width           =   11370
         _ExtentX        =   20055
         _ExtentY        =   4842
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
         FormatStyle(1)  =   "frmACCS515.frx":0000
         FormatStyle(2)  =   "frmACCS515.frx":015C
         FormatStyle(3)  =   "frmACCS515.frx":020C
         FormatStyle(4)  =   "frmACCS515.frx":02C0
         FormatStyle(5)  =   "frmACCS515.frx":0398
         FormatStyle(6)  =   "frmACCS515.frx":0450
         FormatStyle(7)  =   "frmACCS515.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS515.frx":0550
      End
      Begin EMS_Control.SmartTab stbMenu 
         Height          =   450
         Left            =   150
         TabIndex        =   12
         Top             =   4350
         Width           =   8010
         _ExtentX        =   14129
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
      Begin VB.Frame fraDetail 
         BackColor       =   &H00FFFFFF&
         Height          =   1425
         Index           =   0
         Left            =   150
         TabIndex        =   31
         Top             =   4740
         Width           =   11370
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2250
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin EMS.SmartTextBox txtExamineRemak 
            Height          =   315
            Left            =   1140
            TabIndex        =   17
            Top             =   960
            Width           =   10110
            _ExtentX        =   17833
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtExaminePos 
            Height          =   315
            Left            =   7095
            TabIndex        =   16
            Top             =   570
            Width           =   4140
            _ExtentX        =   7303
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1140
            TabIndex        =   13
            Top             =   210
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
         Begin EMS.ComboSelect cboExamineName 
            Height          =   315
            Left            =   1140
            TabIndex        =   15
            Top             =   570
            Width           =   4140
            _ExtentX        =   7303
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
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้ตรวจสอบ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5550
            TabIndex        =   35
            Top             =   570
            Width           =   1410
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   105
            TabIndex        =   34
            Top             =   210
            Width           =   975
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ตรวจสอบ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   75
            TabIndex        =   33
            Top             =   570
            Width           =   1005
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   405
            TabIndex        =   32
            Top             =   960
            Width           =   675
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00C0C0FF&
         Height          =   1425
         Index           =   1
         Left            =   150
         TabIndex        =   36
         Top             =   4740
         Width           =   11370
         Begin VB.CommandButton cmdAccountDetail 
            Caption         =   "รายละเอียดเอกสารการลงบัญชี"
            Height          =   375
            Left            =   8790
            TabIndex        =   54
            Top             =   900
            Width           =   2415
         End
         Begin EMS.SmartTextBox txtRecordName 
            Height          =   315
            Left            =   1020
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   540
            Width           =   4290
            _ExtentX        =   7567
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
         Begin EMS.SmartTextBox txtCloseDate 
            Height          =   315
            Left            =   6915
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   180
            Width           =   1140
            _ExtentX        =   2011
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
         Begin EMS.SmartTextBox txtOrgNameDetail 
            Height          =   315
            Left            =   1740
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   180
            Width           =   3585
            _ExtentX        =   6324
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
         Begin EMS.SmartTextBox txtOrgCodeDetail 
            Height          =   315
            Left            =   1020
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   180
            Width           =   690
            _ExtentX        =   1217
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
         Begin EMS.SmartTextBox txtREcordPos 
            Height          =   315
            Left            =   6915
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   540
            Width           =   4290
            _ExtentX        =   7567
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1020
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   900
            Width           =   7740
            _ExtentX        =   13653
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   250
            MultiLine       =   -1  'True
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
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ปิดบัญชี"
            Height          =   195
            Left            =   75
            TabIndex        =   47
            Top             =   540
            Width           =   855
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปิดบัญชี"
            Height          =   195
            Left            =   6000
            TabIndex        =   46
            Top             =   210
            Width           =   870
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            Height          =   195
            Left            =   240
            TabIndex        =   45
            Top             =   180
            Width           =   690
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้ปิดบัญชี"
            Height          =   195
            Left            =   5610
            TabIndex        =   44
            Top             =   540
            Width           =   1260
         End
         Begin VB.Label lblRemark 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียด"
            Height          =   195
            Left            =   90
            TabIndex        =   43
            Top             =   930
            Width           =   810
         End
      End
   End
End
Attribute VB_Name = "frmACCS515"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS515"
Private Const SCREEN_ID = "ACCS515"
Private Const TITLE_NAME = "การบันทึกตรวจสอบเอกสาร"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private mClsOrg As clsOrg
Private mFromWarningPage As Boolean
Private mBudgetYear As String
Private mMonth As String

Private Enum col
   CHK
   ORG_CODE
   ORG_NAME
   CLOSE_DATE
   RECORDER_NAME
   EXAMINE_DATE
   EXAMINER_NAME
   EXAMINER_STATUS
   '
   EXAMINER_POS
   EXAMINER_REMARK
   RECORDER_DATE
   RECORDER_POS
   
   Remark
   TB_MM_ID
   ORG_ID
   BUDGET_YEAR
   TB_MM_MONTH
   TB_MM_YEAR
   
   CREATE_USER
   CREATE_DATETIME
   UPDATE_USER
   UPDATE_DATETIME
   EXAMINE_USER
   EXAMINE_DATETIME
   EXAMINE_UPD_USER
   EXAMINE_UPD_DATETIME
   count
End Enum

Public Property Let P_FROM_WARNING_PAGE(pValue As Boolean)
   mFromWarningPage = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Public Property Let P_MONTH(pValue As String)
   mMonth = pValue
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   If mFromWarningPage Then
      frmACCS531.ReloadData
   End If
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปิดบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ปิดบัญชี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสอบ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ตรวจสอบ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   
   Call mCArray.Init(col.count)
   
   grdData.Columns(1).Width = 555
   grdData.Columns(2).Width = 1260
   grdData.Columns(3).Width = 2625
   grdData.Columns(4).Width = 1245
   grdData.Columns(5).Width = 2355
   grdData.Columns(6).Width = 1650
   grdData.Columns(7).Width = 2655
   grdData.Columns(8).Width = 1650
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub cboExamineName_Change()
On Error GoTo ErrHandle
   txtExaminePos.Text = cboExamineName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExamineName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExamineName_Click()
On Error GoTo ErrHandle
   txtExaminePos.Text = cboExamineName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExamineName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Change()
On Error GoTo ErrHandle

   Call OnConditionChange

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Click()
On Error GoTo ErrHandle

   Call OnConditionChange
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Change()
On Error GoTo ErrHandle

   Call OnConditionChange
   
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

   Call OnConditionChange
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim val As String
   Dim tmpRow As Long
   Dim i As Long
   tmpRow = grdData.row
   val = ChkAll.value
   For i = 1 To mCArray.ItemCount
      mCArray(i, col.CHK) = ChkAll.value
   Next i
   mCGridEX.Rebind
   ChkAll.value = val

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccountDetail_Click()
On Error GoTo ErrHandle
   Dim sMonth As String
   Dim sYear As String
   Dim frm As frmACCS515_1
   Set frm = New frmACCS515_1
   
   
   Call GetIndexOfCboBudgetMonth(cboMonth, sMonth)
   sYear = txtBudgetYear.Text
   If val(sMonth) >= 10 Then
      sYear = val(sYear) - 1
   End If
   frm.ORG_CODE = mCArray(grdData.row, col.ORG_CODE)
   frm.ORG_NAME = mCArray(grdData.row, col.ORG_NAME)
   frm.ORG_ID = mCArray(grdData.row, col.ORG_ID)
   frm.BUDGET_YEAR = txtBudgetYear.Text
   frm.MM_MONTH = sMonth
   frm.MM_YEAR = sYear
   
   cmdAccountDetail.Enabled = False
   Load frm
   Call Openform_Child(frm, frmMain.hwnd, True)
   cmdAccountDetail.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccountDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Call SetButton(Add)
   Call A5_GetTrialBalanceMM
   
   If mskDate.Visible And mskDate.Enabled Then
      mskDate.SetFocus
   End If
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearData(False, False)
   Call GetData
   Call SetButton(Ready)
   
   
   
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
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim cls As clsValidateCboOfficer
Set cls = New clsValidateCboOfficer
   ValidateData = False
   If Not Validate_Date(mskDate.Text, True, , "วันที่ตรวจสอบ", , True) Then
      mLock.UnlockUI
      Call stbMenu.Click_Tab(0)
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate.Text, mCArray(grdData.row, col.CLOSE_DATE), "วันที่ตรวจสอบ", "วันที่ปิดบัญชี", DATECMP_LESSER) Then
      mLock.UnlockUI
      Call stbMenu.Click_Tab(0)
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboExamineName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ตรวจสอบ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(0)
      If cboExamineName.Enabled Then cboExamineName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtExaminePos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจสอบ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(0)
      If txtExaminePos.Enabled Then txtExaminePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call cls.AddCombo(cboExamineName)
   If Not cls.Validate Then
      mLock.UnlockUI
      Call stbMenu.Click_Tab(0)
      cboExamineName.SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancelApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetButton(Accept)
   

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call SetButton(Initial)
   Call ClearData(True)
   mLock.UnlockUI
   txtBudgetYear.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle

   Call OnCmdOrgClick(MskOrgCode, txtOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateChkGrid() As Boolean
On Error GoTo ErrHandle
ValidateChkGrid = False

Dim i As Long
Dim bHaveChk As Boolean
   
   For i = 1 To mCArray.ItemCount
      bHaveChk = True
      If val(mCArray(i, col.CHK)) <> 0 Then Exit For
      bHaveChk = False
   Next i
   
   If Not bHaveChk Then
      Call GetResMsg(0, " กรุณาเลือกข้อมูลการปิดบัญชีอย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If grdData.Enabled Then grdData.SetFocus
      grdData.col = col.CHK + 1
      ValidateChkGrid = False
      GoTo BEFORE_EXIT
   End If
   
   ValidateChkGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateChkGrid")
   Err.Raise gErrhandler.LastErrNo, "ValidateChkGrid", gErrhandler.LastErrMsg
End Function
Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateChkGrid Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not ValidateData Then GoTo BEFORE_EXIT
      If Not InsertData("Y", "S") Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not InsertData("N", "R") Then GoTo BEFORE_EXIT
   ElseIf iMode = Accept Then
      If Not InsertData("Y", "W") Then GoTo BEFORE_EXIT
   End If
   
   
   
   
      
   Call GetData
   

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
   
   
   If Not validateData_Search Then GoTo BEFORE_EXIT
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

Private Sub cmdSendBack_Click()
On Error GoTo ErrHandle
   
   Call SetButton(edit)
   
   txtExamineRemak.Locked = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSendBack_Click")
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
   cmdApprove.tag = "APPROVE"
   cmdCancelApprove.tag = "CANCEL"
   cmdSendBack.tag = "SEND_BACK"
   cmdSearch.tag = "SEARCH"
   cmdAccountDetail.tag = "DETAIL"
      
      
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg
   Call InitForm_Style(Me, True, True)
   Call Set_TabMenu
   Call initGrid
   Call initCombo
   Call ClearData(True)
   Call SetButton(Initial)
   bFromLoad = True
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   cboExamineName.Clone = gCboOfficer
   cboExamineName.LockLevel = cbsOffice
   
   stbMenu.ShowMenu
   Call stbMenu.Click_Tab(0)
   
   If mFromWarningPage Then
      txtBudgetYear.Text = mBudgetYear
      If cboMonth.ListCount > 0 Then
         cboMonth.Text = LongMonthTH(mMonth)
      End If
      If cboStatus.ListCount > 0 Then
         cboStatus.listindex = 1
      End If
      Call GetData
   End If
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID


   Call Refresh_Tab_Control(Me)
   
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

Private Function LoadData(Optional errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim cls As clsPipeData
Dim i As Long
Dim pdata() As String
Dim sMonth As String
Dim sTbMMYYY As String
LoadData = False

   Call GetIndexOfCboBudgetMonth(cboMonth, sMonth)
   sTbMMYYY = IIf(val(sMonth) < 10, val(txtBudgetYear.Text), val(txtBudgetYear.Text) - 1)
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_MONTH", sMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINE_STATUS", getExamineStatus(cboStatus.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_YYYY", sTbMMYYY) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_LstExamineTrialBalanceMM", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   errcode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   
   If errcode = RET_DATA_NOT_FOUND And iMode <> Initial And iMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT


   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, col.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(col.TB_MM_ID, "TB_MM_ID")
   Call cls.SetValue(col.ORG_ID, "ORG_ID")
   Call cls.SetValue(col.ORG_CODE, "ORG_FULLCODE")
   Call cls.SetValue(col.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(col.CLOSE_DATE, "CLOSE_DATE")
   Call cls.SetValue(col.RECORDER_DATE, "RECORDER_DATE")
   Call cls.SetValue(col.RECORDER_NAME, "RECORDER_NAME")
   Call cls.SetValue(col.RECORDER_POS, "RECORDER_POS")
   Call cls.SetValue(col.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(col.EXAMINER_REMARK, "EXAMINER_REMARK")
   Call cls.SetValue(col.Remark, "REMARK")
   Call cls.SetValue(col.EXAMINER_STATUS, "EXAMINE_STATUS")
   Call cls.SetValue(col.EXAMINE_DATE, "EXAMINE_DATE")
   Call cls.SetValue(col.EXAMINER_NAME, "EXAMINER_NAME")
   Call cls.SetValue(col.EXAMINER_POS, "EXAMINER_POS")
   Call cls.SetValue(col.TB_MM_MONTH, "TB_MM_MONTH")
   Call cls.SetValue(col.TB_MM_YEAR, "TB_MM_YYYY")
   
   Call cls.SetValue(col.CREATE_USER, "CREATE_USER")
   Call cls.SetValue(col.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(col.UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(col.UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(col.EXAMINE_USER, "EXAMINE_USER")
   Call cls.SetValue(col.EXAMINE_DATETIME, "EXAMINE_DATETIME")
   Call cls.SetValue(col.EXAMINE_UPD_USER, "EXAMINE_UPD_USER")
   Call cls.SetValue(col.EXAMINE_UPD_DATETIME, "EXAMINE_UPD_DATETIME")
   
   For i = 0 To Rowcount - 1
      ReDim pdata(col.count) As String
      pdata(col.TB_MM_ID) = cls.GetValue(col.TB_MM_ID)
      pdata(col.ORG_ID) = cls.GetValue(col.ORG_ID)
      pdata(col.ORG_CODE) = Format_Org(cls.GetValue(col.ORG_CODE))
      pdata(col.ORG_NAME) = cls.GetValue(col.ORG_NAME)
      pdata(col.CLOSE_DATE) = ThaiDate(cls.GetValue(col.CLOSE_DATE))
      pdata(col.RECORDER_DATE) = ThaiDate(cls.GetValue(col.RECORDER_DATE))
      pdata(col.RECORDER_NAME) = cls.GetValue(col.RECORDER_NAME)
      pdata(col.RECORDER_POS) = cls.GetValue(col.RECORDER_POS)
      pdata(col.EXAMINER_REMARK) = cls.GetValue(col.EXAMINER_REMARK)
      pdata(col.Remark) = cls.GetValue(col.Remark)
      pdata(col.EXAMINER_STATUS) = cls.GetValue(col.EXAMINER_STATUS)
      pdata(col.EXAMINE_DATE) = ThaiDate(cls.GetValue(col.EXAMINE_DATE))
      pdata(col.EXAMINER_NAME) = cls.GetValue(col.EXAMINER_NAME)
      pdata(col.EXAMINER_POS) = cls.GetValue(col.EXAMINER_POS)
      pdata(col.TB_MM_MONTH) = cls.GetValue(col.TB_MM_MONTH)
      pdata(col.TB_MM_YEAR) = cls.GetValue(col.TB_MM_YEAR)
      pdata(col.BUDGET_YEAR) = cls.GetValue(col.BUDGET_YEAR)
      
      pdata(col.CREATE_USER) = cls.GetValue(col.CREATE_USER)
      pdata(col.CREATE_DATETIME) = ThaiDate(cls.GetValue(col.CREATE_DATETIME))
      pdata(col.UPDATE_USER) = cls.GetValue(col.UPDATE_USER)
      pdata(col.UPDATE_DATETIME) = ThaiDate(cls.GetValue(col.UPDATE_DATETIME))
      
      pdata(col.EXAMINE_USER) = cls.GetValue(col.EXAMINE_USER)
      pdata(col.EXAMINE_DATETIME) = cls.GetValue(col.EXAMINE_DATETIME)
      pdata(col.EXAMINE_UPD_USER) = cls.GetValue(col.EXAMINE_UPD_USER)
      pdata(col.EXAMINE_UPD_DATETIME) = cls.GetValue(col.EXAMINE_UPD_DATETIME)
      mCArray.Add pdata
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

Private Sub FocusGrid()
On Error GoTo ErrHandle
   Dim row As Long
   
   If iMode = Add Then GoTo BEFORE_EXIT
   row = grdData.row
   
   If row < 1 Or mCArray.ItemCount <= 0 Then
      cmdAccountDetail.Enabled = False
      Call ClearData(False, False)
      GoTo BEFORE_EXIT
   End If
   
   cmdAccountDetail.Enabled = cBoolTag(cmdAccountDetail.tag)
   txtOrgCodeDetail.Text = mCArray(row, col.ORG_CODE)
   txtOrgNameDetail.Text = mCArray(row, col.ORG_NAME)
   
   
   txtCloseDate.Text = mCArray(row, col.CLOSE_DATE)
   txtRecordName.Text = mCArray(row, col.RECORDER_NAME)
   txtRecordPos.Text = mCArray(row, col.RECORDER_POS)
   txtRemark.Text = mCArray(row, col.Remark)
   mskDate.Text = IIf(mCArray(row, col.EXAMINE_DATE) <> "", mCArray(row, col.EXAMINE_DATE), gConstMskDate)
   cboExamineName.Text = mCArray(row, col.EXAMINER_NAME)
   txtExaminePos.Text = mCArray(row, col.EXAMINER_POS)
   txtExamineRemak.Text = mCArray(row, col.EXAMINER_REMARK)
   
   txtCreateDate.Text = UserDate(mCArray(row, col.EXAMINE_DATETIME), , True)
   txtUpdateDate.Text = UserDate(mCArray(row, col.EXAMINE_UPD_DATETIME), , True)
   txtCreateUser.Text = mCArray(row, col.EXAMINE_USER)
   txtUpdateUser.Text = mCArray(row, col.EXAMINE_UPD_USER)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData(Optional bClearCondition As Boolean = False, Optional bClearGerid As Boolean = True)
On Error GoTo ErrHandle
   
   Dim ctrl As control
   
   For Each ctrl In Me
      If bClearCondition Then
         Call ClearControlData(ctrl)
      Else
         If ctrl.name <> txtBudgetYear.name And ctrl.name <> MskOrgCode.name And ctrl.name <> txtOrgName.name And _
            ctrl.name <> cboMonth.name And ctrl.name <> cboStatus.name Then
            Call ClearControlData(ctrl)
         End If
      End If
   Next ctrl
   
   If bClearCondition Then Set mClsOrg = New clsOrg
   
   
   If bClearGerid And mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If bClearCondition Then
      If cboStatus.ListCount > 0 Then cboStatus.listindex = 1
      If cboMonth.ListCount > 0 Then cboMonth.Text = LongMonthTH(val(Mid(gCurrentDate, 6, 2)))
      txtBudgetYear.Text = gUser.Default_Budget_Year
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub
Private Sub ChangeGridMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   Select Case mode
      Case Initial, Ready
         grdData.Enabled = True
         grdData.AllowEdit = False
         ChkAll.Enabled = False
      Case Add, edit, Accept
         grdData.AllowEdit = True
         ChkAll.Enabled = True
         grdData.Enabled = True
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeGridMode")
   Err.Raise gErrhandler.LastErrNo, "ChangeGridMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   iMode = mode
   Call SetMode(Me, mode)
   Select Case mode
      Case Initial
         cmdSearch.Visible = True
         cmdClear.Visible = True
         cmdSendBack.Visible = False
         cmdApprove.Visible = False
         cmdCancelApprove.Visible = False
         Call EnableControl(False)
         Call EnableCondition(True)
      Case Add, edit, Accept
         cmdSearch.Visible = False
         cmdClear.Visible = False
         cmdApprove.Visible = False
         cmdSendBack.Visible = False
         cmdCancelApprove.Visible = False
         If iMode = Add Then
            cmdApprove.Visible = True
            cmdApprove.Enabled = False
            Call EnableControl(True)
         ElseIf iMode = edit Then
            cmdSendBack.Visible = True
            cmdSendBack.Enabled = False
            Call EnableControl(False)
         ElseIf iMode = Accept Then
            cmdCancelApprove.Visible = True
            cmdCancelApprove.Enabled = False
            Call EnableControl(False)
            cmdSave.Visible = True
            cmdCancel.Visible = True
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
         End If
         Call EnableCondition(False)
      Case Ready
         cmdSearch.Visible = True
         cmdClear.Visible = True
         cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
         cmdApprove.Visible = True
         cmdSendBack.Visible = False
         cmdCancelApprove.Visible = False
         Call EnableControl(False)
         Call EnableCondition(True)
   End Select
   Call ChkStatus
   Call ChangeGridMode(mode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Private Sub EnableCondition(val As Boolean)
On Error GoTo ErrHandle
   txtBudgetYear.Locked = Not val
   MskOrgCode.Enabled = val
   cmdOrg.Enabled = val
   cboMonth.Enabled = val
   cboStatus.Enabled = val
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableCondition")
   Err.Raise gErrhandler.LastErrNo, "EnableCondition", gErrhandler.LastErrMsg
End Sub
Private Sub EnableControl(val As Boolean)
On Error GoTo ErrHandle
   mskDate.Enabled = val
   cmdDate.Enabled = val
   cboExamineName.Enabled = val
   txtExaminePos.Locked = Not val
   txtExamineRemak.Locked = Not val

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   Err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub

Private Sub GetData()
On Error GoTo ErrHandle
   Dim row As Long
   row = grdData.row
   If row < 1 Then row = 1
   
   If Not LoadData Then
      Call SetButton(Initial)
      Call ClearData
      GoTo BEFORE_EXIT
   End If
   
   Call SetButton(Ready)
   Call FocusGrid
   
   grdData.row = row
   
   Call ChkStatus

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub ChkStatus()
On Error GoTo ErrHandle
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   cmdApprove.Visible = False
   cmdSendBack.Visible = False
   cmdCancelApprove.Visible = False
   
   If cboStatus.Text = EXAMINE_STATUS_W_DESC Then
      cmdApprove.Visible = True
      cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
      cmdSendBack.Visible = True
      cmdSendBack.Enabled = cBoolTag(cmdSendBack.tag)
   ElseIf cboStatus.Text = EXAMINE_STATUS_S_DESC Then
      cmdCancelApprove.Visible = True
      cmdCancelApprove.Enabled = cBoolTag(cmdCancelApprove.tag)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   Err.Raise gErrhandler.LastErrNo, "ChkStatus", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   Dim i As Long
   Dim row As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.col <> col.CHK + 1 Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
      row = grdData.row
   If grdData.col <> 1 Then GoTo BEFORE_EXIT
      
   If mCArray(row, col.CHK) <> "" And mCArray(row, col.CHK) = "1" Then
     mCArray(row, col.CHK) = "0"
   Else: mCArray(row, col.CHK) = "1"
   End If
   
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, col.CHK) = "" Or mCArray(i, col.CHK) = "0" Then ChkAll.value = 0: GoTo BEFORE_EXIT
   Next i

   ChkAll.value = 1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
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
   Err.Raise gErrhandler.LastErrNo, "grdData_RowColChange", gErrhandler.LastErrMsg
End Sub


Private Function InsertData(Status As String, eaxamineStatus As String, Optional confFlag As String = "") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

InsertData = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD, Status, eaxamineStatus, confFlag) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_ApproveTrialBalanceMM", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "CONF_FLAG")
   
   If sData <> "" Then
      pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
      
      If MsgBox(pMsgDetail, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION, , , True) <> vbYes Then
           GoTo BEFORE_EXIT
      End If
      Call CallSASDFree(gSaSc, pSASD, rcode)
      InsertData = InsertData(Status, eaxamineStatus, sData)
      GoTo BEFORE_EXIT
   End If
   
   
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   If iMode = Add Then
      Call GetResMsg(0, GetMsg(COMPLETE, cmdApprove.Caption), , vbInformation, MSG_TITLE_INFORMATION)
   ElseIf iMode = edit Then
      Call GetResMsg(0, GetMsg(COMPLETE, cmdSendBack.Caption), , vbInformation, MSG_TITLE_INFORMATION)
   ElseIf iMode = Accept Then
      Call GetResMsg(0, GetMsg(COMPLETE, cmdCancelApprove.Caption), , vbInformation, MSG_TITLE_INFORMATION)
   End If

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function


Private Function AddVar(pSASD As Long, Status As String, examineStatus As String, confFlag As String) As Boolean
On Error GoTo ErrHandle
   Dim row As String
   Dim count As Long
   Dim i As Long
   
   AddVar = False
   

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINE_STATUS", examineStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINE_REMARK", Trim$(txtExamineRemak.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_NAME", Trim$(cboExamineName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_POS", Trim$(txtExaminePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CONF_FLAG", confFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID_AUDIT_LOG", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, col.CHK)) = 0 Then GoTo NEXT_LOOP
      row = i + 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", mCArray(row, col.ORG_ID), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TB_MM_YYYY", mCArray(row, col.TB_MM_YEAR), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TB_MM_MONTH", mCArray(row, col.TB_MM_MONTH), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TB_MM_ID", mCArray(row, col.TB_MM_ID), count) Then GoTo BEFORE_EXIT
      count = count + 1
NEXT_LOOP:
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", count) Then GoTo BEFORE_EXIT
   
 AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function


Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   stbMenu.ZOrder (1)
   With stbMenu
      Call .AddMenu("ข้อมูลการตรวจสอบ")
      Call .AddMenu("ข้อมูลการปิดบัญชี")
   End With
   fraDetail(0).BackColor = COLOR_TAB_PANEL
   fraDetail(0).Left = 150
   fraDetail(0).Top = 4740
   fraDetail(0).Width = 11370
   fraDetail(0).Height = 1425
   
   
   
   fraDetail(1).BackColor = fraDetail(0).BackColor
   fraDetail(1).Left = fraDetail(0).Left
   fraDetail(1).Top = fraDetail(0).Top
   fraDetail(1).Width = fraDetail(0).Width
   fraDetail(1).Height = fraDetail(0).Height
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   Set mClsOrg = New clsOrg
   MskOrgCode.tag = ""
   txtOrgName.Text = ""
      
   Call OnConditionChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCode_Change")
   Err.Raise gErrhandler.LastErrNo, "MskOrgCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrgCode)
   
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
   If Not GetOrg_Acc(mClsOrg, MskOrgCode) Then
      txtOrgName.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName.Text = mClsOrg.ORG_NAME
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   fraDetail(1).Visible = False
   fraDetail(0).Visible = False
   
   fraDetail(Index).Visible = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function validateData_Search() As Boolean
On Error GoTo ErrHandle
validateData_Search = False
Dim Index As String
   If txtBudgetYear.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtBudgetYear.Text) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If cboMonth.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เดือนที่ปิดบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboMonth.Enabled Then cboMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call GetIndexOfCboBudgetMonth(cboMonth, Index)
   If Index < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เดือนที่ปิดบัญชี", " กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboMonth.Enabled Then cboMonth.SetFocus
      GoTo BEFORE_EXIT
   End If


   If cboStatus.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "สถานะการตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboStatus.Enabled Then cboStatus.SetFocus
      GoTo BEFORE_EXIT
   End If
   If GetListIndexByText(cboStatus) < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "สถานะการตรวจสอบ", " กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboStatus.Enabled Then cboStatus.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(MskOrgCode, txtOrgName, "หน่วยงาน", False, mClsOrg) Then
      mLock.UnlockUI: If MskOrgCode.Enabled Then MskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If

validateData_Search = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validateData_Search")
   Err.Raise gErrhandler.LastErrNo, "validateData_Search", gErrhandler.LastErrMsg
End Function



Private Sub initCombo()
On Error GoTo ErrHandle
   
   Call LoadComboBudgetMonth(cboMonth)
   

   cboStatus.AddItem (EXAMINE_STATUS_N_DESC)
   cboStatus.AddItem (EXAMINE_STATUS_W_DESC)
   cboStatus.AddItem (EXAMINE_STATUS_S_DESC)
   cboStatus.AddItem (EXAMINE_STATUS_R_DESC)
   cboStatus.listindex = 1
   txtBudgetYear.Text = gUser.Default_Budget_Year
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCombo")
   Err.Raise gErrhandler.LastErrNo, "InitCombo", gErrhandler.LastErrMsg
End Sub


Private Function A5_GetTrialBalanceMM() As Boolean
On Error GoTo ErrHandle
Dim tmp As String
Dim pSASD As Long
Dim rcode As Long
Dim errcode As Long

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_GetTrialBalanceMM", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_List(gSaSc, rcode, errcode) Then GoTo BEFORE_EXIT
   
   txtCloseDate.Text = ThaiDate(gCurrentDate)
   If errcode = RET_DATA_NOT_FOUND Then
      cboExamineName.Enabled = True
      mLock.UnlockUI
      Call stbMenu.Click_Tab(0)
      If cboExamineName.Enabled And cboExamineName.Visible Then cboExamineName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboExamineName.Text = "" Then
      cboExamineName.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_NAME")
      txtExaminePos.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_POS")
   End If
   mskDate.Text = ThaiDate(gCurrentDate)
   

   mLock.UnlockUI
   Call stbMenu.Click_Tab(0)
   cboExamineName.SetFocus

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A5_GetTrialBalanceMM")
   Err.Raise gErrhandler.LastErrNo, "A5_GetTrialBalanceMM", gErrhandler.LastErrMsg
End Function

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   Call OnConditionChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub OnConditionChange()
On Error GoTo ErrHandle

   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   Call SetButton(Initial)
   Call ClearData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnConditionChange")
   Err.Raise gErrhandler.LastErrNo, "OnConditionChange", gErrhandler.LastErrMsg
End Sub
