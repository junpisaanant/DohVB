VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS202 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   8460
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   13500
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8460
   ScaleWidth      =   13500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1290
      TabIndex        =   26
      Top             =   6720
      Width           =   1230
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5160
      TabIndex        =   29
      Top             =   6720
      Width           =   1230
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3870
      TabIndex        =   28
      Top             =   6720
      Width           =   1230
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2580
      TabIndex        =   27
      Top             =   6720
      Width           =   1230
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   25
      Top             =   6720
      Width           =   1230
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6780
      Left            =   0
      TabIndex        =   32
      Top             =   -90
      Width           =   11715
      Begin VB.CheckBox chkConfirmCancel 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ให้เลิกเช่า"
         Enabled         =   0   'False
         Height          =   285
         Left            =   8595
         TabIndex        =   35
         Top             =   170
         Width           =   1275
      End
      Begin VB.CheckBox chkNotConfirmCancel 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ไม่ให้เลิกเช่า"
         Enabled         =   0   'False
         Height          =   285
         Left            =   9945
         TabIndex        =   36
         Top             =   170
         Width           =   1500
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   1860
         Left            =   135
         TabIndex        =   45
         Top             =   2970
         Width           =   11370
         Begin EMS.SmartTextBox txtRentDocNo 
            Height          =   315
            Left            =   1680
            TabIndex        =   4
            Top             =   210
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   40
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
         Begin VB.CommandButton cmdDetail_Save 
            Caption         =   "บันทึกรายการ"
            Height          =   345
            Left            =   9945
            TabIndex        =   15
            Top             =   630
            Width           =   1335
         End
         Begin VB.CheckBox chkFlagBeforeRent 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลิกเช่าก่อนเริ่มสัญญาเช่า"
            Height          =   285
            Left            =   4680
            TabIndex        =   8
            Top             =   620
            Width           =   2130
         End
         Begin VB.CommandButton cmdDetail_Add 
            Caption         =   "เพิ่มรายการ"
            Height          =   345
            Left            =   9945
            TabIndex        =   12
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton cmdDetail_Edit 
            Caption         =   "แก้ไขรายการ"
            Height          =   345
            Left            =   9945
            TabIndex        =   13
            Top             =   630
            Width           =   1335
         End
         Begin VB.CommandButton cmdRentDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   3780
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   210
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   2880
            Style           =   1  'Graphical
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1000
            Width           =   315
         End
         Begin VB.CommandButton cmdDohNo 
            Caption         =   "..."
            Height          =   300
            Left            =   7815
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   225
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDohNo 
            Height          =   300
            Left            =   5820
            TabIndex        =   6
            Top             =   225
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   1680
            TabIndex        =   50
            Top             =   620
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   3285
            TabIndex        =   51
            Top             =   620
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtCancelCause 
            Height          =   315
            Left            =   1680
            TabIndex        =   11
            Top             =   1395
            Width           =   7905
            _ExtentX        =   13944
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
            Height          =   300
            Index           =   3
            Left            =   1680
            TabIndex        =   9
            Top             =   1000
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdDetail_Del 
            Caption         =   "ลบรายการ"
            Height          =   345
            Left            =   9945
            TabIndex        =   14
            Top             =   1015
            Width           =   1335
         End
         Begin VB.CommandButton cmdDetail_Cancel 
            Caption         =   "ยกเลิกรายการ"
            Height          =   345
            Left            =   9945
            TabIndex        =   16
            Top             =   1015
            Width           =   1335
         End
         Begin VB.Label lblCancelCause 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สาเหตุการเลิกเช่า"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   315
            TabIndex        =   56
            Top             =   1420
            Width           =   1335
         End
         Begin VB.Label lblRentExpDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2880
            TabIndex        =   52
            Top             =   650
            Width           =   255
         End
         Begin VB.Label lblRentEffDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เริ่มเช่า"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   660
            TabIndex        =   49
            Top             =   650
            Width           =   975
         End
         Begin VB.Label lblRentDocNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่สัญญาเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   300
            TabIndex        =   48
            Top             =   240
            Width           =   1335
         End
         Begin VB.Label lblRentEndDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สิ้นสุดการเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   300
            TabIndex        =   47
            Top             =   1030
            Width           =   1335
         End
         Begin VB.Label lblDohNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4200
            TabIndex        =   46
            Top             =   225
            Width           =   1575
         End
      End
      Begin VB.Frame frameSign 
         BackColor       =   &H00FFFFFF&
         Height          =   1275
         Left            =   120
         TabIndex        =   57
         Top             =   4815
         Width           =   11370
         Begin EMS.ComboSelect cboSignLessorName 
            Height          =   315
            Left            =   7155
            TabIndex        =   21
            Top             =   170
            Width           =   2415
            _ExtentX        =   4260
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   6
            Left            =   8355
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   840
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   5
            Left            =   2880
            Style           =   1  'Graphical
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   850
            Width           =   315
         End
         Begin EMS.SmartTextBox txtSignRenterPos 
            Height          =   315
            Left            =   1680
            TabIndex        =   18
            Top             =   515
            Width           =   2520
            _ExtentX        =   4445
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
         Begin EMS.SmartTextBox txtSignLessorPos 
            Height          =   315
            Left            =   7155
            TabIndex        =   22
            Top             =   515
            Width           =   2415
            _ExtentX        =   4260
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   6
            Left            =   7155
            TabIndex        =   23
            Top             =   860
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   5
            Left            =   1680
            TabIndex        =   19
            Top             =   860
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSignRenterName 
            Height          =   315
            Left            =   1680
            TabIndex        =   17
            Top             =   170
            Width           =   2520
            _ExtentX        =   4445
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
         Begin VB.Label lblSignRenterName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1270
            TabIndex        =   63
            Top             =   180
            Width           =   360
         End
         Begin VB.Label lblSignRenterPos 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1000
            TabIndex        =   62
            Top             =   540
            Width           =   615
         End
         Begin VB.Label lblSignRenterDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1320
            TabIndex        =   61
            Top             =   900
            Width           =   315
         End
         Begin VB.Label lblSignLessorName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ให้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6555
            TabIndex        =   60
            Top             =   180
            Width           =   555
         End
         Begin VB.Label lblSignLessorPos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6510
            TabIndex        =   59
            Top             =   540
            Width           =   600
         End
         Begin VB.Label lblSignLessorDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6785
            TabIndex        =   58
            Top             =   945
            Width           =   315
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6720
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   150
         Width           =   315
      End
      Begin VB.CommandButton cmdDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3820
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   150
         Width           =   315
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   330
         Left            =   210
         TabIndex        =   37
         Top             =   6165
         Width           =   11280
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Index           =   0
            Left            =   645
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   0
            Width           =   1860
            _ExtentX        =   3281
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreateDatetime 
            Height          =   315
            Left            =   3255
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   0
            Width           =   2010
            _ExtentX        =   3545
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   6030
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   0
            Width           =   1860
            _ExtentX        =   3281
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateDatetime 
            Height          =   315
            Left            =   8865
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   0
            Width           =   2100
            _ExtentX        =   3704
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   64
            Top             =   30
            Width           =   615
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5310
            TabIndex        =   44
            Top             =   30
            Width           =   735
         End
         Begin VB.Label lblUpdateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   7935
            TabIndex        =   43
            Top             =   30
            Width           =   915
         End
         Begin VB.Label lblCreateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2565
            TabIndex        =   42
            Top             =   30
            Width           =   855
         End
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1830
         TabIndex        =   0
         Top             =   150
         Width           =   1965
         _ExtentX        =   3466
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
      Begin GridEX20.GridEX GridEX1 
         Height          =   2460
         Left            =   135
         TabIndex        =   55
         Top             =   510
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   4339
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS202.frx":0000
         FormatStyle(2)  =   "frmEMSS202.frx":00E0
         FormatStyle(3)  =   "frmEMSS202.frx":023C
         FormatStyle(4)  =   "frmEMSS202.frx":02EC
         FormatStyle(5)  =   "frmEMSS202.frx":03A0
         FormatStyle(6)  =   "frmEMSS202.frx":0478
         FormatStyle(7)  =   "frmEMSS202.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS202.frx":0550
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   5520
         TabIndex        =   2
         Top             =   150
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ขอเลิกเช่า"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   400
         TabIndex        =   54
         Top             =   195
         Width           =   1335
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   4920
         TabIndex        =   53
         Top             =   190
         Width           =   555
      End
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   6450
      TabIndex        =   30
      Top             =   6720
      Width           =   1350
   End
   Begin VB.CommandButton cmdCancelAppr 
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Left            =   6450
      TabIndex        =   67
      Top             =   6720
      Width           =   1470
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10485
      TabIndex        =   34
      Top             =   6720
      Width           =   1230
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10485
      TabIndex        =   33
      Top             =   6720
      Visible         =   0   'False
      Width           =   1230
   End
   Begin VB.CommandButton cmdCancelConfirm 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10485
      TabIndex        =   66
      Top             =   6720
      Width           =   1230
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9240
      TabIndex        =   31
      Top             =   6720
      Width           =   1230
   End
   Begin VB.CommandButton cmdSaveConfirm 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9210
      TabIndex        =   65
      Top             =   6720
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS202"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS202"
Private Const SCREEN_ID = "EMSS202"
Private Const TITLE_NAME = "การขอเลิกเช่าเครื่องจักรกล"
Private mSCREEN_NO As String

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mClsReport As clsReport

Private Const CONST_COL_COUNT = 13
Private Const CONST_SEQ_NUMBER = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_BETWEEN_DATE = 3
Private Const CONST_CANCEL_DATE = 4
Private Const CONST_CANCEL_CAUSE = 5
Private Const CONST_CANCEL_RENT_D_ID = 6
Private Const CONST_RENT_ID = 7
Private Const CONST_DOH_ID = 8
Private Const CONST_RENT_EFF_DATE = 9
Private Const CONST_RENT_END_DATE = 10
Private Const CONST_FLAG_BEFORE_RENT = 11
Private Const CONST_TRANSPORT = 12


' *** CONST From Service ***
Private Const CONST_SER_COL_COUNT = 12

Private Const CONST_SER_CANCEL_RENT_D_ID = 0
Private Const CONST_SER_RENT_ID = 1
Private Const CONST_SER_RENT_DOC_NO = 2
Private Const CONST_SER_DOH_ID = 3
Private Const CONST_SER_DOH_NO = 4
Private Const CONST_SER_RENT_EFF_DATE = 5
Private Const CONST_SER_RENT_EXP_DATE = 6
Private Const CONST_SER_RENT_END_DATE = 7
Private Const CONST_SER_FLAG_BEFORE_RENT = 8
Private Const CONST_SER_CANCEL_CAUSE = 9
Private Const CONST_SER_TRANSPORT = 10
Private Const CONST_SER_CANCEL_DATE = 11

Private Const CONST_FLAG_APPR_O = "O" 'จัดทำอยู่
Private Const CONST_FLAG_APPR_Y = "Y" 'อนุมัติให้เลิกเช่า
Private Const CONST_FLAG_APPR_N = "N" 'ไม่อนุมัติให้เลิกเช่า

Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private screenMode As TypeMode
Private screenModeDetail As TypeMode

Private Const Check_True As String = 1
Private Const Check_False As String = 0
Dim mRentID As String
Dim mRentDate As String
Dim mDohId As String
Dim mCANCEL_ID As String
Dim mDocNo As String
Dim mCancelDate As String
Dim mFlagAppr As String ' O = จัดทำอยู่ , Y = อนุมัติให้เลิกเช่า , N = ไม่อนุมัติให้เลิกเช่า
Dim mFlagApprOld As String

Dim mCancelRentID As String 'รหัสอ้างอิง
Dim mCancelDocNo As String 'เลขที่หนังสือการขอเลิกเช่าเครื่องจักรกล
Dim mDocDate As String 'วันที่ขอเลิกเช่า หรือ ลงวันที่
Dim mRentOrgId As String 'รหัสอ้างอิงศูนย์เครื่องจักรกลต้นสังกัด

Dim mOrgId As String
Dim mOrgCode As String
Dim mOrgSubCode As String
Dim mOrgName As String


Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridEX1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญาเช่า", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 6, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ช่วงระยะเวลา", 7, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สิ้นสุดการเช่า", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สาเหตุการเลิกเช่า", 6, jgexAlignLeft)

m_TotalWidth = 18

Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEX.InitObject(GridEX1, mCArray, , False)
 GridEX1.Columns(1).Width = 700
 GridEX1.Columns(2).Width = 1500
 GridEX1.Columns(3).Width = 2000
 GridEX1.Columns(4).Width = 2500
 GridEX1.Columns(5).Width = 1500
 GridEX1.Columns(6).Width = 3000
GridEX1.AllowEdit = False
mCGridEX.AutoSortColumn = False
mCGridEX.NotColumnResize = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub loadGOfficer()
On Error GoTo ErrHandle

   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   Dim ctrl As control

   For Each ctrl In Me.Controls
      If TypeOf ctrl Is ComboSelect Then
         ctrl.Clone = gCboOfficer
         ctrl.LockLevel = cbsOffice
      End If
   Next ctrl
   
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadGOfficer")
   Err.Raise gErrhandler.LastErrNo, "loadGOfficer", gErrhandler.LastErrMsg
End Sub

Private Sub cboSignLessorName_Change()
On Error GoTo ErrHandle
   txtSignLessorPos.Text = cboSignLessorName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignLessorName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignLessorName_Click()
On Error GoTo ErrHandle

   txtSignLessorPos.Text = cboSignLessorName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignLessorName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkConfirmCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If chkConfirmCancel.value = CHECKED Then
      mFlagAppr = CONST_FLAG_APPR_Y
      chkNotConfirmCancel.value = Unchecked
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkConfirmCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkFlagBeforeRent_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkFlagBeforeRent.value = CHECKED Then
      mskDate(3).Text = gConstMskDate
      lblRentEndDate.ForeColor = &H0&
      mskDate(3).Enabled = False
      cmdDate(3).Enabled = False
   Else
      lblRentEndDate.ForeColor = &HFF0000
      mskDate(3).Enabled = True
      cmdDate(3).Enabled = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkFlagBeforeRent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkNotConfirmCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If chkNotConfirmCancel.value = CHECKED Then
      mFlagAppr = CONST_FLAG_APPR_N
      chkConfirmCancel.value = Unchecked
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkNotConfirmCancel_Click")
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

   screenMode.Mode = Add
   mCArray.Clear
   mCGridEX.Rebind
   Call ClearField(0)
   chkConfirmCancel.value = vbUnchecked
   chkNotConfirmCancel.value = vbUnchecked
   chkFlagBeforeRent.value = vbUnchecked
   
   Call manageObjectHead(screenMode.Mode)
   Call manageButtonHead(screenMode.Mode)

   Call manageObjectDetail(initial)
   Call manageButtonDetail(initial)

   mLock.UnlockUI
   txtDocNo.SetFocus
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If screenMode.Mode = Add Then
      Call ClearField(0)
      screenMode.Mode = initial
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
   ElseIf screenMode.Mode = edit Then
      txtDocNo.Text = mDocNo
      Call GetData
      screenMode.Mode = Ready
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
   End If
   Call manageObjectHead(screenMode.Mode)
   Call manageButtonHead(screenMode.Mode)
   Call manageObjectDetail(Accept)
   Call manageButtonDetail(Accept)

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

Private Sub cmdCancelAppr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   sDetail = "ยกเลิกยืนยัน" & sDetail
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ' ยกเลิกยืนยัน
   If Not E2_CancelApprCancelRent Then GoTo BEFORE_EXIT
   
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelAppr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


'   mFlagAppr = mFlagApprOld
'
'   If mFlagAppr = CONST_FLAG_APPR_O Then
'      chkConfirmCancel.value = Unchecked
'      chkNotConfirmCancel.value = Unchecked
'   ElseIf mFlagAppr = CONST_FLAG_APPR_Y Then
'      chkConfirmCancel.value = Checked
'      chkNotConfirmCancel.value = Unchecked
'   ElseIf mFlagAppr = CONST_FLAG_APPR_N Then
'      chkConfirmCancel.value = Unchecked
'      chkNotConfirmCancel.value = Checked
'   End If
'
'   screenMode.mode = Ready
'   screenModeDetail.mode = Accept
'
'   Call manageObjectHead(screenMode.mode)
'   Call manageButtonHead(screenMode.mode)
'   Call manageObjectDetail(screenModeDetail.mode)
'   Call manageButtonDetail(screenModeDetail.mode)

   chkConfirmCancel.Enabled = False
   chkNotConfirmCancel.Enabled = False

   cmdSaveConfirm.Enabled = False
   cmdSaveConfirm.Visible = False
   cmdCancelConfirm.Enabled = False
   cmdCancelConfirm.Visible = False
   
   Call GetData
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdDelete_Click
   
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

Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If screenMode.Mode = Ready Then
      If Not Delete_E2_DelCancelRent Then GoTo BEFORE_EXIT
      mCArray.Clear
      mCGridEX.Rebind
      Call ClearField(0)
      screenMode.Mode = initial
      screenModeDetail.Mode = Accept
       
      Call manageObjectHead(screenMode.Mode)
      Call manageButtonHead(screenMode.Mode)
      Call manageObjectDetail(screenModeDetail.Mode)
      Call manageButtonDetail(screenModeDetail.Mode)
   End If
   
   mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub


Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sDetail As String

   If mFlagAppr = CONST_FLAG_APPR_O Then
      mFlagApprOld = mFlagAppr

      screenMode.Mode = Accept
      screenModeDetail.Mode = Accept
   
      Call manageObjectHead(screenMode.Mode)
      Call manageButtonHead(screenMode.Mode)
      Call manageObjectDetail(screenModeDetail.Mode)
      Call manageButtonDetail(screenModeDetail.Mode)

      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = False
      cmdExit.Enabled = False
      
      chkConfirmCancel.Enabled = True
      chkNotConfirmCancel.Enabled = True
      cmdSaveConfirm.Visible = True
      cmdSaveConfirm.Enabled = True
      cmdCancelConfirm.Visible = True
      cmdCancelConfirm.Enabled = True
      
      cmdConfirm.Visible = True
      cmdConfirm.Enabled = False

   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function E2_ApprCancelRent() As Boolean
On Error GoTo ErrHandle
   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long

   E2_ApprCancelRent = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      
   ' *** Input Head ***
   If Not SASDAddVar(gSASc, pSASD, "CANCEL_RENT_ID", mCancelRentID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR", mFlagAppr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_USER", gUserName) Then GoTo BEFORE_EXIT
   
   ' *** Input Detail ***
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT

   Dim pRecordCount As String
   Dim pRentID As String
   Dim pDohID As String
   Dim pDohNo As String
   Dim pCancelDate As String
   Dim pFlagBeforeRent As String
   Dim pCancelCause As String
   Dim pTransport As String
   Dim pBetweenDate() As String
   
   Dim sDate1 As String
   Dim sDate2 As String
   Dim gCurrentDate As String
   Dim Date1 As Date
   Dim Date2 As Date
   Dim pMsgUpdateCalRent As String

   pRecordCount = CStr(mCArray.ItemCount)
   
   ' ************************************** Input Detail ****************************************
   For i = 1 To mCArray.ItemCount
      pRentID = mCArray(i, CONST_RENT_ID)
      pDohID = mCArray(i, CONST_DOH_ID)
      pDohNo = mCArray(i, CONST_DOH_NO)
      pCancelDate = mCArray(i, CONST_CANCEL_DATE)
      pFlagBeforeRent = mCArray(i, CONST_FLAG_BEFORE_RENT)
      pBetweenDate = Strings.Split(mCArray(i, CONST_BETWEEN_DATE), "-")
      
      If pFlagBeforeRent = "N" Then
         If Trim$(pCancelDate) <> ClearMskEd(mskDate(3)) Then
            If Not Validate_Date(pCancelDate, True, , lblRentEndDate.Caption, , False) Then
               GoTo BEFORE_EXIT
            End If
            If DateCompare(Trim$(pBetweenDate(0)), Trim$(pCancelDate)) >= 0 Then
               If DateCompare(Trim$(pCancelDate), Trim$(pBetweenDate(1))) >= 0 Then
      
               Else
                  Call GetResMsg(0, GetMsg(Invalid_Data, lblRentEndDate.Caption & " หมายเลขเครื่องจักร " & pDohNo & " ", "เนื่องจากไม่อยู่ในช่วง วันที่เริ่มเช่า - ถึง"), "", vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            Else
               Call GetResMsg(0, GetMsg(Invalid_Data, lblRentEndDate.Caption & " หมายเลขเครื่องจักร " & pDohNo & " ", "เนื่องจากไม่อยู่ในช่วง วันที่เริ่มเช่า - ถึง"), "", vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
                                       
            gCurrentDate = (Left$(gCurrentDateTime, 10))
               
            sDate1 = DateDMY2YMD(pCancelDate)
            sDate2 = gCurrentDate
               
            Date1 = DateSerial(Left$(sDate1, 4), Mid$(sDate1, 6, 2), Mid$(sDate1, 9, 2))
            Date2 = DateSerial(Left$(sDate2, 4), Mid$(sDate2, 6, 2), Mid$(sDate2, 9, 2))
               
'            If DateDiff("d", Date1, Date2) > 0 Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, lblRentEndDate.Caption, vbNewLine & "[DD/MM/YYYY วันที่ต้องไม่น้อยกว่าวันที่ปัจจุบัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               GoTo BEFORE_EXIT
'            End If
         End If
      End If
   
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_ID", Trim$(pRentID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", Trim$(pDohID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "CANCEL_DATE", DateDMY2YMD(Trim$(pCancelDate)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_BEFORE_RENT", Trim$(pFlagBeforeRent), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_EFF_DATE", DateDMY2YMD(Trim$(pBetweenDate(0))), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_END_DATE", DateDMY2YMD(Trim$(pBetweenDate(1))), i - 1) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_EFF_DATE", DateDMY2YMD(Trim$(mskDate(1).Text)), i - 1) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_END_DATE", DateDMY2YMD(Trim$(mskDate(2).Text)), i - 1) Then GoTo BEFORE_EXIT
   Next i


   If Not CallService(gSASc, "E2_ApprCancelRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   pMsgUpdateCalRent = gSASc.SASDGetValue(rcode, "UPDATE_CAL_RENT")
   If pMsgUpdateCalRent <> "" Then
      Call MsgBox(pMsgUpdateCalRent, vbInformation, MSG_TITLE_INFORMATION)
   End If

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Run_Data_Ready, cmdConfirm.Caption), , vbInformation, MSG_TITLE_INFORMATION)

   E2_ApprCancelRent = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E2_ApprCancelRent")
   Err.Raise gErrhandler.LastErrNo, "E2_ApprCancelRent", gErrhandler.LastErrMsg
End Function


Private Function E2_CancelApprCancelRent() As Boolean
On Error GoTo ErrHandle
   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long

   E2_CancelApprCancelRent = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      
   ' *** Input Head ***
   If Not SASDAddVar(gSASc, pSASD, "CANCEL_RENT_ID", mCancelRentID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
   ' *** Input Detail ***
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT

   Dim pRecordCount As String
   Dim pRentID As String
   Dim pDohID As String
   Dim pCancelDate As String
   Dim pFlagBeforeRent As String
   Dim pCancelCause As String
   Dim pTransport As String
   
   pRecordCount = CStr(mCArray.ItemCount)
   
   ' ************************************** Input Detail ****************************************
   For i = 1 To mCArray.ItemCount
      pRentID = mCArray(i, CONST_RENT_ID)
      pDohID = mCArray(i, CONST_DOH_ID)
      pCancelDate = mCArray(i, CONST_CANCEL_DATE)
      pFlagBeforeRent = mCArray(i, CONST_FLAG_BEFORE_RENT)
   
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_ID", Trim$(pRentID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", Trim$(pDohID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "CANCEL_DATE", DateDMY2YMD(Trim$(pCancelDate)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_BEFORE_RENT", Trim$(pFlagBeforeRent), i - 1) Then GoTo BEFORE_EXIT
      
      'If Not SASDAddVar_Array(gSASc, pSASD, "CANCEL_CAUSE", Trim$(pFlagBeforeRent), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_EFF_DATE", DateDMY2YMD(Trim$(mskDate(1).Text)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_END_DATE", DateDMY2YMD(Trim$(mskDate(2).Text)), i - 1) Then GoTo BEFORE_EXIT
      
   Next i


   If Not CallService(gSASc, "E2_CancelApprCancelRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Run_Data_Ready, cmdCancelAppr.Caption), , vbInformation, MSG_TITLE_INFORMATION)

   E2_CancelApprCancelRent = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E2_CancelApprCancelRent")
   Err.Raise gErrhandler.LastErrNo, "E2_CancelApprCancelRent", gErrhandler.LastErrMsg
End Function




Private Sub cmdDetail_Add_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   screenModeDetail.Mode = Add
   
'   Call manageObjectHead(Accept)
'   Call manageButtonHead(Accept)
   Call manageObjectDetail(screenModeDetail.Mode)
   Call manageButtonDetail(screenModeDetail.Mode)
   
   Call ClearDetail

   cmdAdd.Visible = True
   cmdAdd.Enabled = False
   cmdExit.Visible = False
   
   mLock.UnlockUI
   txtRentDocNo.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Add_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ClearDetail()
On Error GoTo ErrHandle

   txtRentDocNo.Text = ""
   mskDohNo.Text = ClearMskEd(mskDohNo)
   mskDate(1).Text = ClearMskEd(mskDate(1))
   mskDate(2).Text = ClearMskEd(mskDate(2))
   mskDate(3).Text = ClearMskEd(mskDate(3))
   txtCancelCause.Text = ""
   mRentID = ""
   mRentDate = ""
   chkFlagBeforeRent.value = Unchecked
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Function

Private Sub cmdDetail_Cancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearDetail

   If GridEX1.ItemCount < 1 Then
      screenModeDetail.Mode = initial
   Else
      screenModeDetail.Mode = Ready
      Call FillData
   End If
      
   Call manageObjectHead(screenMode.Mode)
   Call manageButtonHead(screenMode.Mode)
   Call manageObjectDetail(screenModeDetail.Mode)
   Call manageButtonDetail(screenModeDetail.Mode)
   
   If screenMode.Mode = Add Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = False
   ElseIf screenMode.Mode = edit Then
      cmdEdit.Visible = True
      cmdEdit.Enabled = False
   End If
   
   cmdExit.Visible = False
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Cancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Del_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sDetail As String
   Dim i As Long
   Dim iRow As Long
   
   sDetail = Replace("", "ข้อมูลรายละเอียด", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   iRow = GridEX1.row

   mCArray.Remove (iRow)
   mCGridEX.Rebind

   If GridEX1.ItemCount < 1 Then
      screenModeDetail.Mode = initial
      Call ClearDetail
   Else
      screenModeDetail.Mode = Ready
   End If
   
   Call manageObjectDetail(screenModeDetail.Mode)
   Call manageButtonDetail(screenModeDetail.Mode)
   
   mLock.UnlockUI
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Del_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Edit_Click()
On Error GoTo ErrHandle
   Dim mRowCurrent As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

    If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         mRowCurrent = GridEX1.row - 1
         Call FillData
      End If
   End If

'   If Not ValidateDataDetail Then GoTo BEFORE_EXIT
   
   screenModeDetail.Mode = edit
'   Call manageObjectHead(Accept)
'   Call manageButtonHead(Accept)
   Call manageObjectDetail(screenModeDetail.Mode)
   Call manageButtonDetail(screenModeDetail.Mode)
   If screenMode.Mode = Add Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = False
   Else
      cmdEdit.Visible = True
      cmdEdit.Enabled = False
   End If
   
   cmdExit.Visible = False
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdDetail_Save_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDataDetail Then GoTo BEFORE_EXIT
   
   If screenModeDetail.Mode = Add Then
      If Not InsertDetailInGrid Then GoTo BEFORE_EXIT
      screenModeDetail.Mode = Ready
      Call manageButtonHead(Add)
      Call manageObjectHead(Add)
      Call manageObjectDetail(screenModeDetail.Mode)
   Else
      If UpdateDetailInGrid Then
         screenModeDetail.Mode = Ready
         Call manageButtonHead(edit)
         Call manageObjectHead(edit)
         Call manageObjectDetail(screenModeDetail.Mode)
      End If
   End If
   
    Call manageButtonDetail(screenModeDetail.Mode)

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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


Private Function ValidateDataDetail() As Boolean
On Error GoTo ErrHandle
Dim sDate1 As String
Dim sDate2 As String
Dim gCurrentDate As String
Dim Date1 As Date
Dim Date2 As Date
   ValidateDataDetail = False
   
   If Trim$(txtRentDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentDocNo.Enabled Then txtRentDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDohNo.Text) = gConstMachineFormat9 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDohNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If chkFlagBeforeRent.value = Unchecked Then
      If mskDate(3).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblRentEndDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If mskDate(3).Enabled Then mskDate(3).SetFocus
         GoTo BEFORE_EXIT
      End If
      

      
      If Trim$(mskDate(3).Text) <> ClearMskEd(mskDate(3)) Then
         
         If Not Validate_Date(mskDate(3).Text, True, , lblRentEndDate.Caption, , False) Then
            mLock.UnlockUI: If mskDate(3).Enabled Then mskDate(3).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If DateCompare(Trim$(mskDate(1).Text), Trim$(mskDate(3).Text)) >= 0 Then
            If DateCompare(Trim$(mskDate(3).Text), Trim$(mskDate(2).Text)) >= 0 Then

            Else
               Call GetResMsg(0, GetMsg(Invalid_Data, lblRentEndDate.Caption, "เนื่องจากไม่อยู่ในช่วง วันที่เริ่มเช่า - ถึง"), "", vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI: If mskDate(3).Enabled Then mskDate(3).SetFocus
               GoTo BEFORE_EXIT
            End If
         Else
            Call GetResMsg(0, GetMsg(Invalid_Data, lblRentEndDate.Caption, "เนื่องจากไม่อยู่ในช่วง วันที่เริ่มเช่า - ถึง"), "", vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If mskDate(3).Enabled Then mskDate(3).SetFocus
            GoTo BEFORE_EXIT
         End If
         
                     
         gCurrentDate = (Left$(gCurrentDateTime, 10))
         
         sDate1 = DateDMY2YMD(mskDate(3).Text)
         sDate2 = gCurrentDate
         
         Date1 = DateSerial(Left$(sDate1, 4), Mid$(sDate1, 6, 2), Mid$(sDate1, 9, 2))
         Date2 = DateSerial(Left$(sDate2, 4), Mid$(sDate2, 6, 2), Mid$(sDate2, 9, 2))
         
'         If DateDiff("d", Date1, Date2) > 0 Then
'            Call GetResMsg(0, GetMsg(Invalid_Data, lblRentEndDate.Caption, vbNewLine & "[DD/MM/YYYY วันที่ต้องไม่น้อยกว่าวันที่ปัจจุบัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            GoTo BEFORE_EXIT
'         End If
         
         
      End If
      
   End If

   ValidateDataDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDataDetail", gErrhandler.LastErrMsg
End Function


Private Function InsertDetailInGrid() As Boolean
 On Error GoTo ErrHandle

   Dim pData() As String
   
   Dim pRentDocNo As String
   Dim pDohNo As String
   Dim pRentEffDate As String
   Dim pRentEndDate As String
   Dim pFlagBeforeRent As String
   Dim pCancelDate As String
   Dim pCancelCause As String
   
   InsertDetailInGrid = False

   pRentDocNo = Trim$(txtRentDocNo.Text)
   pDohNo = Trim$(mskDohNo.Text)
   pRentEffDate = Trim$(mskDate(1).Text)
   pRentEndDate = Trim$(mskDate(2).Text)
   If chkFlagBeforeRent.value = CHECKED Then
      pFlagBeforeRent = ACTIVE_CODE
   Else
      pFlagBeforeRent = CANCEL_CODE
   End If
   pCancelDate = Trim$(mskDate(3).Text)
   pCancelCause = Trim$(txtCancelCause.Text)
      
   ReDim pData(CONST_COL_COUNT) As String
   
   If GridEX1.ItemCount < 1 Then
      pData(CONST_SEQ_NUMBER) = 1
   Else
      pData(CONST_SEQ_NUMBER) = GridEX1.ItemCount + 1
   End If
   
   pData(CONST_DOC_NO) = pRentDocNo
   pData(CONST_DOH_NO) = pDohNo
   pData(CONST_BETWEEN_DATE) = pRentEffDate & " - " & pRentEndDate
   If pCancelDate = gConstMskDate Then
      pData(CONST_CANCEL_DATE) = ""
   Else
      pData(CONST_CANCEL_DATE) = pCancelDate
   End If
   If pFlagBeforeRent = ACTIVE_CODE Then pData(CONST_CANCEL_DATE) = ""
   
   pData(CONST_CANCEL_CAUSE) = pCancelCause
   
   pData(CONST_CANCEL_RENT_D_ID) = ""
   pData(CONST_RENT_ID) = mRentID 'มาจากการ Call Lookup เลขที่สัญญาเช่า
   pData(CONST_DOH_ID) = mDohId 'มาจากการ Call Lookup หมายเลขเครื่องจักรกล
   pData(CONST_RENT_EFF_DATE) = DateDMY2YMD(pRentEffDate)
   pData(CONST_RENT_END_DATE) = DateDMY2YMD(pRentEndDate)
   pData(CONST_FLAG_BEFORE_RENT) = pFlagBeforeRent
   pData(CONST_TRANSPORT) = ""

   mCArray.Add pData
   mCGridEX.Rebind
   Call ClearDetail
   mCGridEX.MoveLast
   Call FillData
   
   InsertDetailInGrid = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertDetailInGrid")
   Err.Raise gErrhandler.LastErrNo, "InsertDetailInGrid", gErrhandler.LastErrMsg
End Function


Private Function UpdateDetailInGrid() As Boolean
On Error GoTo ErrHandle
   Dim pRentDocNo As String
   Dim pDohNo As String
   Dim pRentEffDate As String
   Dim pRentEndDate As String
   Dim pFlagBeforeRent As String
   Dim pCancelDate As String
   Dim pCancelCause As String

   UpdateDetailInGrid = False

   pRentDocNo = Trim$(txtRentDocNo.Text)
   pDohNo = Trim$(mskDohNo.Text)
   pRentEffDate = Trim$(mskDate(1).Text)
   pRentEndDate = Trim$(mskDate(2).Text)
   If chkFlagBeforeRent.value = CHECKED Then
      pFlagBeforeRent = ACTIVE_CODE
   Else
      pFlagBeforeRent = CANCEL_CODE
   End If
   pCancelDate = Trim$(mskDate(3).Text)
   pCancelCause = Trim$(txtCancelCause.Text)
   
   mCArray.data(GridEX1.row, CONST_DOC_NO) = pRentDocNo
   mCArray.data(GridEX1.row, CONST_DOH_NO) = pDohNo
   mCArray.data(GridEX1.row, CONST_BETWEEN_DATE) = pRentEffDate & " - " & pRentEndDate
   If pCancelDate = gConstMskDate Then
      mCArray.data(GridEX1.row, CONST_CANCEL_DATE) = ""
   Else
      mCArray.data(GridEX1.row, CONST_CANCEL_DATE) = pCancelDate
   End If
   If pFlagBeforeRent = ACTIVE_CODE Then mCArray.data(GridEX1.row, CONST_CANCEL_DATE) = ""
   mCArray.data(GridEX1.row, CONST_CANCEL_CAUSE) = pCancelCause
   
   mCArray.data(GridEX1.row, CONST_CANCEL_RENT_D_ID) = ""
   mCArray.data(GridEX1.row, CONST_RENT_ID) = mRentID
   mCArray.data(GridEX1.row, CONST_DOH_ID) = mDohId
   mCArray.data(GridEX1.row, CONST_RENT_EFF_DATE) = DateDMY2YMD(pRentEffDate)
   mCArray.data(GridEX1.row, CONST_RENT_END_DATE) = DateDMY2YMD(pRentEndDate)
   mCArray.data(GridEX1.row, CONST_FLAG_BEFORE_RENT) = pFlagBeforeRent
   mCArray.data(GridEX1.row, CONST_TRANSPORT) = ""
      
   mCGridEX.RefreshRowIndex (GridEX1.row)
   Call ClearDetail
   Call FillData

   UpdateDetailInGrid = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateDetailInGrid")
   Err.Raise gErrhandler.LastErrNo, "UpdateDetailInGrid", gErrhandler.LastErrMsg
End Function


Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS202_1
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mRentID = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentDocNo.Enabled Then txtRentDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS202_1
   
   frm.RENT_ID = mRentID
   frm.RENT_DATE = mRentDate
   frm.DOH_NO = Trim$(txtRentDocNo.Text)
   
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.gDOH_NO) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      mskDohNo.Text = frm.gDOH_NO
      mDohId = frm.gDOH_ID
      mskDate(1).Text = gConstMskDate
      mskDate(2).Text = gConstMskDate
      mskDate(1).Text = frm.gEFF_DATE
      mskDate(2).Text = frm.gEND_DATE

      mLock.UnlockUI

   End If
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   screenMode.Mode = edit
   screenModeDetail.Mode = Ready
   
   Call manageObjectHead(screenMode.Mode)
   Call manageButtonHead(screenMode.Mode)
   
   Call manageObjectDetail(screenModeDetail.Mode)
   Call manageButtonDetail(screenModeDetail.Mode)
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle

   Call cmdSearch_Click
   
BEFORE_EXIT:
'   Screen.MousePointer = vbDefault
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long

'#############  Load Form Preview ################
   Load frmPreview
      
   Set mClsReport = New clsRptEMSF205
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   
   Call mClsReport.AddParam(Trim$(txtDocNo.Text), "DOC_NO")
   Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
'   Call mClsReport.AddParam(gUser.ORG_ID, "ORG_ID")
'   Call mClsReport.AddParam(gUser.Org_Code, "ORG_CODE")
'   Call mClsReport.AddParam(gUser.Org_SubCode, "ORG_SUB_CODE")
'   Call mClsReport.AddParam(gUser.ORG_NAME, "ORG_NAME")
   Call mClsReport.AddParam(mOrgId, "ORG_ID")
   Call mClsReport.AddParam(mOrgCode, "ORG_CODE")
   Call mClsReport.AddParam(mOrgSubCode, "ORG_SUB_CODE")
   Call mClsReport.AddParam(mOrgName, "ORG_NAME")
   
'############# Preview Report ################
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentDocNo_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS234
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS234
   
   frm.RENT_TYPE = RENT_TYPE_R
   frm.FlagRenderCombo = True
   frm.FlagFixUserOrg = True
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.gDOC_NO) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      mLock.UnlockUI
      
      txtRentDocNo.Text = frm.gDOC_NO
      
      mRentID = frm.gRENT_ID
      mRentDate = frm.gRENT_DATE

   End If

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentDocNo_Click")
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
   
   If GridEX1.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายการที่ต้องการเลิกเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If screenMode.Mode = Add Then
      If Not Insert_E2_InsCancelRent Then GoTo BEFORE_EXIT
      mDocNo = Trim$(txtDocNo.Text)
      If Load_GetCancelRent Then
         screenMode.Mode = Ready
         screenModeDetail.Mode = Accept
      End If
   Else
      If Not Update_E2_UpdCancelRent Then GoTo BEFORE_EXIT
      mDocNo = Trim$(txtDocNo.Text)
      Call Load_GetCancelRent
      screenMode.Mode = Ready
      screenModeDetail.Mode = Accept
   End If
   
   Call manageObjectHead(screenMode.Mode)
   Call manageButtonHead(screenMode.Mode)
   
   Call manageObjectDetail(screenModeDetail.Mode)
   Call manageButtonDetail(screenModeDetail.Mode)
   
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

Private Sub cmdSaveConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   sDetail = "ยืนยัน" & sDetail
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(chkConfirmCancel.value) = 0 And val(chkNotConfirmCancel.value) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ให้เลิกเช่า/ไม่ให้เลิกเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If chkConfirmCancel.Enabled Then chkConfirmCancel.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mFlagApprOld = CONST_FLAG_APPR_O Then
      ' ยืนยัน
      If Not E2_ApprCancelRent Then GoTo BEFORE_EXIT
      
   End If
   
   Call GetData

   chkConfirmCancel.Enabled = False
   chkNotConfirmCancel.Enabled = False

   cmdSaveConfirm.Enabled = False
   cmdSaveConfirm.Visible = False
   cmdCancelConfirm.Enabled = False
   cmdCancelConfirm.Visible = False
   cmdCancelAppr.Visible = False
   cmdCancelAppr.Enabled = cBoolTag(cmdCancelAppr.tag)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS235
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set frm = New frmEMSS235
   frm.show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.gDOC_NO) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      mDocNo = frm.gDOC_NO
      txtDocNo.Text = mDocNo
      mskDate(0) = frm.gDOC_DATE

      Call GetData

      
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
   End If
   Unload frm
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNum_Cancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function FillData() As Boolean
On Error GoTo ErrHandle
   Dim pFlagBeforeRent As String
   Dim pDohNo As String
   Dim pCancelDate As String
   Dim pRentEffDate As String
   Dim pRentEndDate As String

   FillData = False
   
   txtRentDocNo.Text = mCArray(GridEX1.row, CONST_DOC_NO)
   
   pDohNo = mCArray(GridEX1.row, CONST_DOH_NO)
   If pDohNo <> "" Then
      mskDohNo.Text = pDohNo
   End If
   
   pRentEffDate = ThaiDate(mCArray(GridEX1.row, CONST_RENT_EFF_DATE))
   If pRentEffDate <> "" Then
      mskDate(1).Text = pRentEffDate
   Else
      mskDate(1).Text = ClearMskEd(mskDate(1))
   End If
   
   pRentEndDate = ThaiDate(mCArray(GridEX1.row, CONST_RENT_END_DATE))
   If pRentEndDate <> "" Then
      mskDate(2).Text = pRentEndDate
   Else
      mskDate(2).Text = ClearMskEd(mskDate(2))
   End If
   
   pFlagBeforeRent = mCArray(GridEX1.row, CONST_FLAG_BEFORE_RENT)
   If pFlagBeforeRent = ACTIVE_CODE Then
      chkFlagBeforeRent.value = CHECKED
   Else
      chkFlagBeforeRent.value = Unchecked
   End If
   
   pCancelDate = mCArray(GridEX1.row, CONST_CANCEL_DATE)
   If pCancelDate <> "" Then
      mskDate(3).Text = pCancelDate
   Else
      mskDate(3).Text = ClearMskEd(mskDate(3))
   End If
   
   txtCancelCause.Text = mCArray(GridEX1.row, CONST_CANCEL_CAUSE)
   
   mRentID = mCArray(GridEX1.row, CONST_RENT_ID)
   mDohId = mCArray(GridEX1.row, CONST_DOH_ID)
   
    FillData = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function




Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

'   Call Refresh_Tab_Control(Me)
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
   Dim i As Integer
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdConfirm.tag = "CONFIRM"
   cmdCancelAppr.tag = "CANCEL"
   cmdPrint.tag = "PRINT"
   
   Call InitForm_Style(Me, True, True, True)
   screenMode.Mode = initial
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(GridEX1, mCArray, , False)
   Call modUtil.Grid_Init_Default(GridEX1, False, True, True)
   Call InitGrid
   Call loadGOfficer
   
   Call SetMode(Me, screenMode.Mode)
  ' Call SetButton(screenMode.mode, Me)
   Call manageObjectHead(screenMode.Mode)
   Call manageButtonHead(screenMode.Mode)
   Call manageObjectDetail(Accept)
   Call manageButtonDetail(Accept)

   mskDohNo.Mask = GetDohMask

   cmdSaveConfirm.Visible = False
   cmdSaveConfirm.Enabled = False
   cmdCancelConfirm.Visible = False
   cmdCancelConfirm.Enabled = False

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(5).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(6).Picture = LoadResPicture("CALENDAR", 0)
   
   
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmEMSS202_1 = Nothing
   Set frmEMSS229 = Nothing
   Set frmEMSS234 = Nothing
   Set frmEMSS235 = Nothing
   'Set frmEMSS239 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub ClearField(Index As Integer)
On Error GoTo ErrHandle
   Dim obj As control

   If Index = 0 Then  ' clear all field
      txtDocNo.Text = ""
   ElseIf Index = 1 Then 'Clear Detail Only
      
   End If
   
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.Name <> txtDocNo.Name Then
         obj.Text = ""
      End If
      If (TypeOf obj Is MaskEdBox) Then
         obj.Text = ClearMskEd(obj)
      End If
      If (TypeOf obj Is ComboSelect) Then
         obj.Text = ""
      End If
   Next obj
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Function ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Function

Private Function Insert_E2_InsCancelRent() As Boolean
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sCancel_rent As String
Dim sDOC_DATE As String
Dim sRent_id As String
Dim sDOH_ID As String
Dim sCancel_date As String
Dim sTransport As String
Dim sCause As String
Dim sFLAG_APPR As String
Dim sSTART_DATE As String
Dim sEND_DATE As String
Dim sYYYY_Cancel_date As String
Dim sMM_Cancel_date As String
   Insert_E2_InsCancelRent = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT
   
   
   'Call Service
   If Not CallService(gSASc, "E2_InsCancelRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   
   Insert_E2_InsCancelRent = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Insert_E2_InsCancelRent")
   Err.Raise gErrhandler.LastErrNo, "Insert_E2_InsCancelRent", gErrhandler.LastErrMsg
End Function


Private Function Update_E2_UpdCancelRent() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

Update_E2_UpdCancelRent = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_UpdCancelRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Edit Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)

   Update_E2_UpdCancelRent = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_E2_UpdCancelRent")
   Err.Raise gErrhandler.LastErrNo, "Update_E2_UpdCancelRent", gErrhandler.LastErrMsg
End Function


Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sFLAG_CURRENT As String
   Dim pFlagAppr As String
   Dim i As Long

   Input_InsVarData = False

   ' *********************************** Input Head **************************************
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "CANCEL_DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", Trim$(DateDMY2YMD(Trim$(mskDate(0).Text)))) Then
      GoTo BEFORE_EXIT
   End If
   
   If screenMode.Mode = Add Then
      pFlagAppr = CONST_FLAG_APPR_O
   ElseIf screenMode.Mode = edit Then
      pFlagAppr = mFlagAppr
   End If
   If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR", pFlagAppr) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "SIGN_RENTER_NAME", Trim$(txtSignRenterName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "SIGN_RENTER_POS", Trim$(txtSignRenterPos.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(5).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "SIGN_RENTER_DATE", Trim$(DateDMY2YMD(Trim$(mskDate(5).Text)))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "SIGN_LESSOR_NAME", Trim$(cboSignLessorName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "SIGN_LESSOR_POS", Trim$(txtSignLessorPos.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(6).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "SIGN_LESSOR_DATE", Trim$(DateDMY2YMD(Trim$(mskDate(6).Text)))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   
   If screenMode.Mode = edit Then
      If Not SASDAddVar(gSASc, pSASD, "CANCEL_RENT_ID", mCancelRentID) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   ' *********************************************************************************************
   
   
   Dim pRecordCount As String
   Dim pRentID As String
   Dim pDohID As String
   Dim pCancelDate As String
   Dim pFlagBeforeRent As String
   Dim pCancelCause As String
   Dim pTransport As String
   
   pRecordCount = CStr(mCArray.ItemCount)
   
   ' ************************************** Input Detail ****************************************
   For i = 1 To mCArray.ItemCount
      pRentID = mCArray(i, CONST_RENT_ID)
      pDohID = mCArray(i, CONST_DOH_ID)
      pCancelDate = mCArray(i, CONST_CANCEL_DATE)
      pFlagBeforeRent = mCArray(i, CONST_FLAG_BEFORE_RENT)
      pCancelCause = mCArray(i, CONST_CANCEL_CAUSE)
      pTransport = mCArray(i, CONST_TRANSPORT)
   
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_ID", Trim$(pRentID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", Trim$(pDohID), i - 1) Then GoTo BEFORE_EXIT
      If pCancelDate <> "" Then
         If Not SASDAddVar_Array(gSASc, pSASD, "CANCEL_DATE", DateDMY2YMD(Trim$(pCancelDate)), i - 1) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar_Array(gSASc, pSASD, "CANCEL_DATE", "", i - 1) Then GoTo BEFORE_EXIT
      End If
      

      
      If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_BEFORE_RENT", Trim$(pFlagBeforeRent), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "CANCEL_CAUSE", Trim$(pCancelCause), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "TRANSPORT", Trim$(pTransport), i - 1) Then GoTo BEFORE_EXIT
   
   Next i
   
   
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", pRecordCount) Then
      GoTo BEFORE_EXIT
   End If

   
   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function


Private Function Delete_E2_DelCancelRent() As Boolean
On Error GoTo ErrHandle
   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long

   Delete_E2_DelCancelRent = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "CANCEL_RENT_ID", mCancelRentID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_DelCancelRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   Delete_E2_DelCancelRent = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_E2_DelCancelRent")
   Err.Raise gErrhandler.LastErrNo, "Delete_E2_DelCancelRent", gErrhandler.LastErrMsg
End Function


Private Function Load_GetCancelRent() As Boolean
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sCancel_rent As String
   Dim sFLAG_APPR As String
   Dim pData() As String
   
   Dim pTmpDate1 As String
   Dim pTmpDate2 As String
   
   Dim pCancelRentDID As String
   Dim pRentID As String
   Dim pRentDocNo As String
   Dim pDohID As String
   Dim pDohNo As String
   Dim pRentEffDate As String
   Dim pRentExpDate As String
   Dim pRentEndDate As String
   Dim pFlagBeforeRent As String
   Dim pCancelCause As String
   Dim pTransport As String
   Dim pCancelDate As String
   Dim pCancelEndDate As String
   
   Dim cls As clsPipeData
   Dim i As Long

   Load_GetCancelRent = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", mDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gBudgetEquipType.NonGov_Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
    
   rcode = gSASc.CallService("E2_GetCancelRent", pSASD, 60)

   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_GetCancelRent" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E2_GetCancelRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblDocNo.Caption) Then GoTo BEFORE_EXIT


' *** Get Data Header ***
   mCancelRentID = SASDGetValue(gSASc, rcode, "CANCEL_RENT_ID")
   mCancelDocNo = SASDGetValue(gSASc, rcode, "CANCEL_DOC_NO")
   mDocDate = SASDGetValue(gSASc, rcode, "DOC_DATE")
   mFlagAppr = SASDGetValue(gSASc, rcode, "FLAG_APPR")
   mRentOrgId = SASDGetValue(gSASc, rcode, "RENT_ORG_ID")
   mOrgId = SASDGetValue(gSASc, rcode, "RENT_ORG_ID")
   mOrgCode = SASDGetValue(gSASc, rcode, "ORG_CODE")
   mOrgSubCode = SASDGetValue(gSASc, rcode, "ORG_SUBCODE")
   mOrgName = SASDGetValue(gSASc, rcode, "ORG_NAME")
   txtSignRenterName.Text = SASDGetValue(gSASc, rcode, "SIGN_RENTER_NAME")
   txtSignRenterPos.Text = SASDGetValue(gSASc, rcode, "SIGN_RENTER_POS")
   pTmpDate1 = SASDGetValue(gSASc, rcode, "SIGN_RENTER_DATE")
   If pTmpDate1 <> "" Then
      mskDate(5).Text = ThaiDate(pTmpDate1)
   Else
      mskDate(5).Text = gConstMskDate
   End If
   
   cboSignLessorName.Text = SASDGetValue(gSASc, rcode, "SIGN_LESSOR_NAME")
   txtSignLessorPos.Text = SASDGetValue(gSASc, rcode, "SIGN_LESSOR_POS")
   pTmpDate2 = SASDGetValue(gSASc, rcode, "SIGN_LESSOR_DATE")
   If pTmpDate2 <> "" Then
      mskDate(6).Text = ThaiDate(pTmpDate2)
   Else
      mskDate(6).Text = gConstMskDate
   End If
   
   txtCreateUser(0).Text = SASDGetValue(gSASc, rcode, "CREATE_USER")
   txtUpdateUser.Text = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSASc, rcode, "CREATE_DATETIME"))
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSASc, rcode, "UPDATE_DATETIME"))
   

' *** Get Data Detail ***
   sData = SASDGetValue(gSASc, rcode, "RECORD_COUNT")
   RowCount = val(sData)

   If RowCount >= 1 Then
      mCArray.Clear
      mCGridEX.Rebind
      
      Set cls = New clsPipeData
      If Not cls.init(gSASc, RowPipe, RowCount, CONST_SER_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
      
      ReDim pData(CONST_COL_COUNT - 1) As String
      'ReDim mTmpDataCancelDate(RowCount) As String
   
      For i = 0 To RowCount - 1
      
         Call cls.SetValue(i, "RECORD")
        
         pCancelRentDID = cls.GetValue(i)
         pRentID = cls.GetValue(i)
         pDohID = cls.GetValue(i)
         pDohNo = cls.GetValue(i)
         pRentDocNo = cls.GetValue(i)
         pRentEffDate = cls.GetValue(i)
         pRentExpDate = cls.GetValue(i)
         pRentEndDate = cls.GetValue(i)
         pFlagBeforeRent = cls.GetValue(i)
         pCancelCause = cls.GetValue(i)
         pTransport = cls.GetValue(i)
         pCancelDate = cls.GetValue(i)
         pCancelEndDate = cls.GetValue(i)
         
         
         pData(CONST_SEQ_NUMBER) = i + 1
         pData(CONST_DOC_NO) = pRentDocNo
         pData(CONST_DOH_NO) = Format_Machine(pDohNo)
         If mFlagAppr = CONST_FLAG_APPR_O Then
            pData(CONST_BETWEEN_DATE) = ThaiDate(pRentEffDate) & " - " & ThaiDate(pRentEndDate)
         Else
            pData(CONST_BETWEEN_DATE) = ThaiDate(pRentEffDate) & " - " & ThaiDate(pCancelEndDate)
         End If
         pData(CONST_CANCEL_DATE) = ThaiDate(pCancelDate)
         pData(CONST_CANCEL_CAUSE) = pCancelCause
   
         pData(CONST_CANCEL_RENT_D_ID) = pCancelRentDID
         pData(CONST_RENT_ID) = pRentID
         pData(CONST_DOH_ID) = pDohID
         pData(CONST_RENT_EFF_DATE) = pRentEffDate
         If mFlagAppr = CONST_FLAG_APPR_O Then
            pData(CONST_RENT_END_DATE) = pRentEndDate
         Else
            pData(CONST_RENT_END_DATE) = pCancelEndDate
         End If
         pData(CONST_FLAG_BEFORE_RENT) = pFlagBeforeRent
         pData(CONST_TRANSPORT) = pTransport
      
         mCArray.Add pData
         
         pRentEffDate = ""
         pRentEndDate = ""
         
      Next i
      
      mCGridEX.Rebind
   End If
   'GoTo BEFORE_EXIT
   

   If mFlagAppr = CONST_FLAG_APPR_O Then
      chkConfirmCancel.value = Unchecked
      chkNotConfirmCancel.value = Unchecked
      cmdCancel.Enabled = False
      cmdCancel.Visible = False
      cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
      cmdConfirm.Visible = True
   ElseIf mFlagAppr = CONST_FLAG_APPR_Y Then
      chkConfirmCancel.value = CHECKED
      chkNotConfirmCancel.value = Unchecked
      cmdCancelAppr.Enabled = cBoolTag(cmdCancelAppr.tag)
      cmdCancel.Visible = True
      cmdConfirm.Enabled = False
      cmdConfirm.Visible = False
   ElseIf mFlagAppr = CONST_FLAG_APPR_N Then
      chkConfirmCancel.value = Unchecked
      chkNotConfirmCancel.value = CHECKED
      cmdCancelAppr.Enabled = cBoolTag(cmdCancelAppr.tag)
      cmdCancel.Visible = True
      cmdConfirm.Enabled = False
      cmdConfirm.Visible = False
   Else
      chkConfirmCancel.value = Unchecked
      chkNotConfirmCancel.value = Unchecked
      cmdCancelAppr.Enabled = False
      cmdCancel.Visible = False
      cmdConfirm.Enabled = False
      cmdConfirm.Visible = True
   End If

   Load_GetCancelRent = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Load_GetCancelRent")
   Err.Raise gErrhandler.LastErrNo, "Load_GetCancelRent", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer

   ValidateData = False
   
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , lblDocDate.Caption, , False) Then
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
  
   If Trim$(txtRentDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentDocNo.Enabled Then txtRentDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDohNo.Text) = ClearMskEd(mskDohNo) Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDohNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If chkFlagBeforeRent.value = Unchecked Then
      If mskDate(3).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblRentEndDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If mskDate(3).Enabled Then mskDate(3).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtSignRenterName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSignRenterName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtSignRenterName.Enabled Then txtSignRenterName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtSignRenterPos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSignRenterPos.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtSignRenterPos.Enabled Then txtSignRenterPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(5).Text, True, , lblSignRenterDate.Caption) Then
      mLock.UnlockUI: If mskDate(5).Enabled Then mskDate(5).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(5).Text, lblDocDate.Caption, lblSignRenterDate.Caption, True, False) Then
      Call GetResMsg(0, "วันที่ (ผู้เช่า) ต้องไม่น้อยกว่าลงวันที่สัญญาขอเลิกเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(5).Enabled Then mskDate(5).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboSignLessorName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSignLessorName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboSignLessorName.Enabled Then cboSignLessorName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtSignLessorPos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSignLessorPos.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtSignLessorPos.Enabled Then txtSignLessorPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(6).Text, True, , lblSignLessorDate.Caption) Then
      
      mLock.UnlockUI: If mskDate(6).Enabled Then mskDate(6).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(6).Text, "", "", True, False) Then
      Call GetResMsg(0, "วันที่ (ผู้ให้เช่า) ต้องไม่น้อยกว่าลงวันที่สัญญาขอเลิกเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(6).Enabled Then mskDate(6).SetFocus
      GoTo BEFORE_EXIT
   End If
   Call cls.AddCombo(cboSignLessorName)
   If Not cls.Validate Then GoTo BEFORE_EXIT

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


'Private Function GetDataDoh_no() As Boolean
'On Error GoTo ErrHandle
'Dim sFormat As String
'
'   GetDataDoh_no = False
'
'   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
'      sFormat = gConstMachineFormat9
'   Else 'นอกเงินทุน
'      sFormat = gConstMachineFormat8
'   End If
'
'   If mskMachineNo.Text = sFormat Then
'      mLock.UnlockUI: If mskMachineNo.enabled Then mskMachineNo.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
'
'   If Not LoadDataMskDoh_id Then
'      mLock.UnlockUI: If mskMachineNo.enabled Then mskMachineNo.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   GetDataDoh_no = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "GetDataDoh_no")
'   Err.Raise gErrhandler.LastErrNo, "GetDataDoh_no", gErrhandler.LastErrMsg
'End Function


Private Function GetDataRent() As Boolean
On Error GoTo ErrHandle

   GetDataRent = False

'   If Not ValidateRent Then GoTo BEFORE_EXIT

   If Not Load_GetRent Then
      mLock.UnlockUI: If txtRentDocNo.Enabled Then txtRentDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   GetDataRent = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataRent")
   Err.Raise gErrhandler.LastErrNo, "GetDataRent", gErrhandler.LastErrMsg
End Function


Private Function Load_GetRent() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pTmp1 As String
   Dim sData As String
   Dim pDohNo As String
   Dim pDocNoLike As String
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Load_GetRent = False
   
   pDohNo = Trim$(txtRentDocNo.Text)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If pDohNo = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentDocNo.Enabled Then txtRentDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   pDohNo = ReplaceStarWithPercent(Trim$(txtRentDocNo.Text), pDocNoLike)
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO_LIKE", pDocNoLike) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SRH_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE", RENT_TYPE_R) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_FROM", gUser.ORG_FULLCODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_TO", gUser.ORG_FULLCODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", pDohNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   ' Call Service
   If Not CallService(gSASc, "E2_LstRentNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      mRentID = pDataReturn(0)
      txtRentDocNo.Text = pDataReturn(1)
   Next i

   Load_GetRent = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Load_GetRent")
   Err.Raise gErrhandler.LastErrNo, "Load_GetRent", gErrhandler.LastErrMsg
End Function


Private Function Load_GetCancelRentNum() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sData2 As String
Dim pData() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim pDataReturn() As String
Dim RowCount As Long
Dim Colcount As String
Dim cls As clsPipeData

Dim i As Long

   Load_GetCancelRentNum = False

   'mArray.Clear
   pSASD = gSASc.SASDAlloc

   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   sDOC_NO = ReplaceStarWithPercent(Trim$(txtDocNo.Text), sDoc_no_like)
   
   If Trim$(txtDocNo.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSASc, "E2_LstCancelRentNum", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sData = SASDGetValue(gSASc, rcode, "ROWS")
   sData2 = SASDGetValue(gSASc, rcode, "COLUMNS")
   
   RowCount = val(sData)
   Colcount = val(sData2)

   If RowCount < 1 Then GoTo BEFORE_EXIT
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(0, "DOC_NO")
   Call cls.SetValue(1, "DOC_DATE")
   Call cls.SetValue(2, "RENT_ORG_ID")
   Call cls.SetValue(3, "RENT_ORG_CODE")
   Call cls.SetValue(4, "RENT_ORG_NAME")
   Call cls.SetValue(5, "DOH_ID")
   Call cls.SetValue(6, "DOH_NO")
   Call cls.SetValue(7, "FLAG_APPR")
   Call cls.SetValue(8, "CANCEL_DATE")
   Call cls.SetValue(9, "RENT_DOC_NO")
   
   
   ReDim pDataReturn(CONST_COL_COUNT - 1) As String
   
   Call GetData_Record_Array(gSASc, rcode, pDataReturn, 0)
   mDocNo = pDataReturn(0)
   txtDocNo.Text = mDocNo
   mskDate(0) = UserDateToThai(pDataReturn(1))
      
   Load_GetCancelRentNum = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Load_GetCancelRentNum")
   Err.Raise gErrhandler.LastErrNo, "Load_GetCancelRentNum", gErrhandler.LastErrMsg
End Function


Private Sub manageObjectHead(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim i As Long
   
   If sMode = Add Then
      txtDocNo.Enabled = True
      cmdDocNo.Visible = True
      cmdDocNo.Enabled = False
      mskDate(0).Enabled = True
      cmdDate(0).Enabled = True
      
      txtSignRenterName.Enabled = True
      txtSignRenterPos.Enabled = True
      mskDate(5).Enabled = True
      cmdDate(5).Enabled = True
      cboSignLessorName.Enabled = True
      txtSignLessorPos.Enabled = True
      mskDate(6).Enabled = True
      cmdDate(6).Enabled = True
   
   ElseIf sMode = edit Then
      txtDocNo.Enabled = True
      cmdDocNo.Visible = cBoolTag(cmdDocNo.tag)
      cmdDocNo.Enabled = False
      mskDate(0).Enabled = True
      cmdDate(0).Enabled = True
      
      txtSignRenterName.Enabled = True
      txtSignRenterPos.Enabled = True
      mskDate(5).Enabled = True
      cmdDate(5).Enabled = True
      cboSignLessorName.Enabled = True
      txtSignLessorPos.Enabled = True
      mskDate(6).Enabled = True
      cmdDate(6).Enabled = True
   
   ElseIf sMode = initial Then
      txtDocNo.Enabled = True
      cmdDocNo.Visible = True
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDate(0).Enabled = False
      cmdDate(0).Enabled = False
      
      txtSignRenterName.Enabled = False
      txtSignRenterPos.Enabled = False
      mskDate(5).Enabled = False
      cmdDate(5).Enabled = False
      cboSignLessorName.Enabled = False
      txtSignLessorPos.Enabled = False
      mskDate(6).Enabled = False
      cmdDate(6).Enabled = False
   
   ElseIf sMode = Ready Then
      txtDocNo.Enabled = True
      cmdDocNo.Visible = True
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDate(0).Enabled = False
      cmdDate(0).Enabled = False
      
      txtSignRenterName.Enabled = False
      txtSignRenterPos.Enabled = False
      mskDate(5).Enabled = False
      cmdDate(5).Enabled = False
      cboSignLessorName.Enabled = False
      txtSignLessorPos.Enabled = False
      mskDate(6).Enabled = False
      cmdDate(6).Enabled = False
   Else
      txtDocNo.Enabled = False
      cmdDocNo.Visible = True
      cmdDocNo.Enabled = False
      mskDate(0).Enabled = False
      cmdDate(0).Enabled = False
      
      txtSignRenterName.Enabled = False
      txtSignRenterPos.Enabled = False
      mskDate(5).Enabled = False
      cmdDate(5).Enabled = False
      cboSignLessorName.Enabled = False
      txtSignLessorPos.Enabled = False
      mskDate(6).Enabled = False
      cmdDate(6).Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageObjectHead")
   Err.Raise gErrhandler.LastErrNo, "manageObjectHead", gErrhandler.LastErrMsg
End Sub


Private Sub manageButtonHead(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
  
   If sMode = Add Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = False
      cmdEdit.Visible = False
      cmdEdit.Enabled = False
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = False
      cmdSearch.Enabled = False
      cmdPrint.Visible = False
      cmdPrint.Enabled = False
      cmdConfirm.Visible = False
      cmdConfirm.Enabled = False
      cmdCancelAppr.Visible = False
      cmdCancelAppr.Enabled = False
      cmdSave.Visible = True
      cmdSave.Enabled = True
      cmdCancel.Visible = True
      cmdCancel.Enabled = True
      cmdExit.Visible = False
      cmdExit.Enabled = False
      chkConfirmCancel.value = vbUnchecked
      chkNotConfirmCancel.value = vbUnchecked
      
   ElseIf sMode = edit Then
      cmdAdd.Visible = False
      cmdAdd.Enabled = False
      cmdEdit.Visible = True
      cmdEdit.Enabled = False
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = False
      cmdSearch.Enabled = False
      cmdPrint.Visible = False
      cmdPrint.Enabled = False
      cmdConfirm.Visible = False
      cmdConfirm.Enabled = False
      cmdCancelAppr.Visible = False
      cmdCancelAppr.Enabled = False
      cmdSave.Visible = True
      cmdSave.Enabled = True
      cmdCancel.Visible = True
      cmdCancel.Enabled = True
      cmdExit.Visible = False
      cmdExit.Enabled = False
      
   ElseIf sMode = Ready Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Visible = True
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Visible = True
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdSearch.Visible = True
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdPrint.Visible = True
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = True
      cmdExit.Enabled = True
      
   ElseIf sMode = initial Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Visible = False
      cmdEdit.Enabled = False
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = True
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdPrint.Visible = False
      cmdPrint.Enabled = False
      cmdConfirm.Visible = False
      cmdConfirm.Enabled = False
      cmdCancelAppr.Visible = False
      cmdCancelAppr.Enabled = False
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = True
      cmdExit.Enabled = True
   
   Else 'Mode Enable = False
      cmdAdd.Visible = False
      cmdAdd.Enabled = False
      cmdEdit.Visible = False
      cmdEdit.Enabled = False
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = False
      cmdSearch.Enabled = False
      cmdPrint.Visible = False
      cmdPrint.Enabled = False
      cmdConfirm.Visible = False
      cmdConfirm.Enabled = False
      cmdCancelAppr.Visible = False
      cmdCancelAppr.Enabled = False
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = True
      cmdExit.Enabled = True
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButtonHead")
   Err.Raise gErrhandler.LastErrNo, "manageButtonHead", gErrhandler.LastErrMsg
End Sub


Private Sub manageObjectDetail(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim i As Long

If sMode = Add Then
   txtRentDocNo.Visible = True
   txtRentDocNo.Enabled = True
   cmdRentDocNo.Enabled = True
   mskDohNo.Enabled = False
   cmdDohNo.Enabled = True
   chkFlagBeforeRent.Enabled = True
   mskDate(1).Enabled = False
   mskDate(2).Enabled = False
   mskDate(3).Enabled = True
   cmdDate(3).Enabled = True
   GridEX1.Enabled = False
   txtCancelCause.Enabled = True
   
ElseIf sMode = edit Then
   txtRentDocNo.Enabled = True
   cmdRentDocNo.Enabled = True
   mskDohNo.Enabled = False
   cmdDohNo.Enabled = True
   chkFlagBeforeRent.Enabled = True
   mskDate(1).Enabled = False
   mskDate(2).Enabled = False
   mskDate(3).Enabled = True
   cmdDate(3).Enabled = True
   GridEX1.Enabled = False
   txtCancelCause.Enabled = True
   If chkFlagBeforeRent.value = 1 Then
      mskDate(3).Enabled = False
      cmdDate(3).Enabled = False
   End If

ElseIf sMode = initial Then
   txtRentDocNo.Enabled = False
   cmdRentDocNo.Enabled = False
   mskDohNo.Enabled = False
   cmdDohNo.Enabled = False
   chkFlagBeforeRent.Enabled = False
   mskDate(1).Enabled = False
   mskDate(2).Enabled = False
   mskDate(3).Enabled = False
   cmdDate(3).Enabled = False
   txtCancelCause.Enabled = False
   GridEX1.Enabled = True

ElseIf sMode = Ready Then
   txtRentDocNo.Enabled = False
   cmdRentDocNo.Enabled = False
   mskDohNo.Enabled = False
   cmdDohNo.Enabled = False
   chkFlagBeforeRent.Enabled = False
   mskDate(3).Enabled = False
   cmdDate(3).Enabled = False
   txtCancelCause.Enabled = False
   GridEX1.Enabled = True
Else
   txtRentDocNo.Enabled = False
   cmdRentDocNo.Enabled = False
   mskDohNo.Enabled = False
   cmdDohNo.Enabled = False
   chkFlagBeforeRent.Enabled = False
   mskDate(1).Enabled = False
   mskDate(2).Enabled = False
   mskDate(3).Enabled = False
   cmdDate(3).Enabled = False
   txtCancelCause.Enabled = False
   GridEX1.Enabled = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageObjectDetail")
   Err.Raise gErrhandler.LastErrNo, "manageObjectDetail", gErrhandler.LastErrMsg
End Sub


Private Sub manageButtonDetail(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

If sMode = Add Then
   cmdDetail_Add.Visible = True
   cmdDetail_Add.Enabled = False
   cmdDetail_Edit.Visible = False
   cmdDetail_Edit.Enabled = False
   cmdDetail_Del.Visible = False
   cmdDetail_Del.Enabled = False
   
   cmdDetail_Save.Visible = True
   cmdDetail_Save.Enabled = True
   cmdDetail_Cancel.Visible = True
   cmdDetail_Cancel.Enabled = True
   
'
'
'   cmdDetail_Add.Top = 225
'   cmdDetail_Save.Top = 630
'   cmdDetail_Save.Left = 9945
'   cmdDetail_Cancel.Top = 1015
'   cmdDetail_Cancel.Left = 9945
'   cmdDetail_Del.Top = cmdDetail_Cancel.Top
   
ElseIf sMode = edit Then
   cmdDetail_Add.Visible = False
   cmdDetail_Add.Enabled = False
   cmdDetail_Edit.Visible = True
   cmdDetail_Edit.Enabled = False
   cmdDetail_Del.Visible = False
   cmdDetail_Del.Enabled = False
   
   cmdDetail_Save.Visible = True
   cmdDetail_Save.Enabled = True
   cmdDetail_Cancel.Visible = True
   cmdDetail_Cancel.Enabled = True
   cmdDetail_Edit.top = cmdDetail_Add.top
'   cmdDetail_Edit.Top = 225
'   cmdDetail_Save.Top = 630
'   cmdDetail_Save.Left = 9945
'   cmdDetail_Cancel.Top = 1015
'   cmdDetail_Cancel.Left = 9945
   
ElseIf sMode = Ready Then
   cmdDetail_Add.Visible = True
   cmdDetail_Add.Enabled = True
   cmdDetail_Edit.Visible = True
   cmdDetail_Edit.Enabled = True
   cmdDetail_Del.Visible = True
   cmdDetail_Del.Enabled = True
   
   cmdDetail_Save.Visible = False
   cmdDetail_Save.Enabled = False
   cmdDetail_Cancel.Visible = False
   cmdDetail_Cancel.Enabled = False
   cmdDetail_Edit.top = cmdDetail_Save.top
'   cmdDetail_Add.Top = 225
'   cmdDetail_Edit.Top = 630
'   cmdDetail_Edit.Left = 9945
'   cmdDetail_Del.Top = 1015
'   cmdDetail_Del.Left = 9945
   
ElseIf sMode = initial Then

   cmdDetail_Add.Visible = True
   cmdDetail_Add.Enabled = True
   cmdDetail_Edit.Visible = True
   cmdDetail_Edit.Enabled = False
   cmdDetail_Del.Visible = True
   cmdDetail_Del.Enabled = False
   
   cmdDetail_Save.Visible = False
   cmdDetail_Save.Enabled = False
   cmdDetail_Cancel.Visible = False
   cmdDetail_Cancel.Enabled = False
'
'   cmdDetail_Add.Top = 225

Else 'Mode Enable = False
   cmdDetail_Add.Visible = True
   cmdDetail_Add.Enabled = False
   cmdDetail_Edit.Visible = True
   cmdDetail_Edit.Enabled = False
   cmdDetail_Del.Visible = True
   cmdDetail_Del.Enabled = False
   
   cmdDetail_Edit.top = cmdDetail_Save.top
   cmdDetail_Del.top = cmdDetail_Cancel.top
   
   cmdDetail_Save.Visible = False
   cmdDetail_Save.Enabled = False
   cmdDetail_Cancel.Visible = False
   cmdDetail_Cancel.Enabled = False
   
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "manageButtonDetail", gErrhandler.LastErrMsg
End Sub


Private Sub GridEx1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Dim mRowCurrent As Long
    
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mRowCurrent = GridEX1.row - 1
   Call FillData

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If screenMode.Mode <> Ready Then GoTo BEFORE_EXIT
      
   Call ClearField(1)
   chkConfirmCancel.value = vbUnchecked
   chkNotConfirmCancel.value = vbUnchecked
   chkFlagBeforeRent.value = vbUnchecked
   screenMode.Mode = initial
   Call SetMode(Me, screenMode.Mode)
   Call SetButton(screenMode.Mode, Me)
   Call manageObjectHead(screenMode.Mode)
   Call manageButtonHead(screenMode.Mode)
   Call manageObjectDetail(Accept)
   Call manageButtonDetail(Accept)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
         
   If KeyCode <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyDown_Permission(cmdDocNo.tag, KeyCode) Then GoTo BEFORE_EXIT
   If screenMode.Mode = Add Or screenMode.Mode = edit Then GoTo BEFORE_EXIT
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Load_GetCancelRentNum Then
      'Call GetResMsg(0, GetMsg(No_Data_Found, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call GetData
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub GetData()
On Error GoTo ErrHandle
   

   If Not Load_GetCancelRent Then GoTo BEFORE_EXIT
   
   Call FillData
   screenMode.Mode = Ready
   screenModeDetail.Mode = Accept

   Call manageObjectHead(screenMode.Mode)
   Call manageButtonHead(screenMode.Mode)
   Call manageObjectDetail(screenModeDetail.Mode)
   Call manageButtonDetail(screenModeDetail.Mode)
   
   If mFlagAppr = CONST_FLAG_APPR_O Then
      cmdCancelAppr.Visible = False
      cmdCancelAppr.Enabled = False
      cmdConfirm.Visible = True
      cmdCancelAppr.Visible = False
      cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
   Else
      cmdCancelAppr.Visible = False
      cmdCancelAppr.Enabled = cBoolTag(cmdCancelAppr.tag)
      cmdConfirm.Visible = False
      cmdConfirm.Enabled = False
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   End If
      

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Sub txtRentDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mskDohNo.Text = ClearMskEd(mskDohNo)
   
   mskDate(1).Text = gConstMskDate
   mskDate(2).Text = gConstMskDate
   mskDate(3).Text = gConstMskDate
   chkFlagBeforeRent.value = vbUnchecked
   mRentID = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRentDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If Not Load_GetRent Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
