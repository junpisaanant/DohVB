VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS416 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7860
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7860
   ScaleWidth      =   12240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.SmartTextBox txtHeadReason 
      Height          =   315
      Left            =   2130
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   765
      Width           =   8040
      _ExtentX        =   14182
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
   Begin EMS.SmartTextBox txtYear 
      Height          =   315
      Left            =   2460
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   3210
      Width           =   735
      _ExtentX        =   1296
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
   Begin EMS.SmartTextBox txtModel_name 
      Height          =   315
      Left            =   2460
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   2850
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   556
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
   Begin EMS.SmartTextBox txtMech_name 
      Height          =   315
      Left            =   3510
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   2490
      Width           =   3885
      _ExtentX        =   6853
      _ExtentY        =   556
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
   Begin EMS.SmartTextBox txtMech_no 
      Height          =   315
      Left            =   2460
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   2490
      Width           =   1005
      _ExtentX        =   1773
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
   Begin EMS.SmartTextBox txtOrg_id_to 
      Height          =   315
      Left            =   2460
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   2130
      Width           =   735
      _ExtentX        =   1296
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
   Begin EMS.SmartTextBox txtOrg_name_to 
      Height          =   315
      Left            =   3240
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   2130
      Width           =   4155
      _ExtentX        =   7329
      _ExtentY        =   556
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
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   62
      Top             =   6735
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   11
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดเครื่องจักรกล"
         Height          =   2700
         Left            =   90
         TabIndex        =   33
         Top             =   1320
         Width           =   11535
         Begin EMS.SmartTextBox txtOrg_name_fr 
            Height          =   315
            Left            =   3150
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   540
            Width           =   4155
            _ExtentX        =   7329
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtOrg_id_fr 
            Height          =   315
            Left            =   2370
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   540
            Width           =   735
            _ExtentX        =   1296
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
         Begin GridEX20.GridEX grdData 
            Height          =   2055
            Left            =   7410
            TabIndex        =   63
            Top             =   210
            Width           =   4005
            _ExtentX        =   7064
            _ExtentY        =   3625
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
            FormatStyle(1)  =   "frmACCS416.frx":0000
            FormatStyle(2)  =   "frmACCS416.frx":015C
            FormatStyle(3)  =   "frmACCS416.frx":020C
            FormatStyle(4)  =   "frmACCS416.frx":02C0
            FormatStyle(5)  =   "frmACCS416.frx":0398
            FormatStyle(6)  =   "frmACCS416.frx":0450
            FormatStyle(7)  =   "frmACCS416.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS416.frx":0550
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ศูนย์เครื่องจักรกลที่ซ่อม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   210
            TabIndex        =   40
            Top             =   960
            Width           =   1995
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ยี่ห้อ / รุ่น"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   960
            TabIndex        =   39
            Top             =   1680
            Width           =   1275
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   150
            TabIndex        =   38
            Top             =   1320
            Width           =   2085
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   8
            Left            =   240
            TabIndex        =   37
            Top             =   600
            Width           =   1965
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ปีงบประมาณ"
            Height          =   195
            Left            =   1365
            TabIndex        =   36
            Top             =   2040
            Width           =   870
         End
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อมูลหลังการปรับปรุง"
         Height          =   1230
         Left            =   90
         TabIndex        =   18
         Top             =   5040
         Width           =   11535
         Begin EMS.SmartTextBox txtDeValueACCR_O 
            Height          =   315
            Left            =   2130
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   720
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
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   360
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
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   720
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
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   360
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
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   720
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
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   360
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
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   720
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
         Begin VB.Label lblDepValue 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   9120
            TabIndex        =   32
            Top             =   420
            Width           =   195
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3600
            TabIndex        =   31
            Top             =   780
            Width           =   195
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9120
            TabIndex        =   30
            Top             =   780
            Width           =   195
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "มูลค่าสุทธิ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6945
            TabIndex        =   29
            Top             =   780
            Width           =   660
         End
         Begin VB.Label lblDepValue 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเสื่อมราคาสินทรัพย์รายเดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   5430
            TabIndex        =   28
            Top             =   420
            Width           =   2175
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ส่วนต่างค่าเสื่อมราคาสินทรัพย์ที่ลงบัญชีแล้ว"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   780
            TabIndex        =   27
            Top             =   420
            Width           =   2985
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเสื่อมสะสม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1125
            TabIndex        =   26
            Top             =   780
            Width           =   900
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   120
         TabIndex        =   53
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   120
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
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   120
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
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   120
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
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   120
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
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   61
            Top             =   180
            Width           =   555
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   60
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   59
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   58
            Top             =   180
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเอกสาร"
         Height          =   1185
         Left            =   90
         TabIndex        =   12
         Top             =   150
         Width           =   11535
         Begin EMS.SmartTextBox txtDoc_date 
            Height          =   315
            Left            =   5910
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   300
            Width           =   1005
            _ExtentX        =   1773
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
         Begin VB.CommandButton cmdSearchHeader 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   3720
            TabIndex        =   13
            Top             =   300
            Width           =   375
         End
         Begin EMS.SmartTextBox txtHeadDoc_no 
            Height          =   315
            Left            =   2040
            TabIndex        =   14
            Top             =   300
            Width           =   1650
            _ExtentX        =   2910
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
         Begin VB.Label lblStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ : "
            ForeColor       =   &H000000FF&
            Height          =   285
            Left            =   7680
            TabIndex        =   66
            Top             =   330
            Width           =   3585
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสาร"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   1035
            TabIndex        =   17
            Top             =   345
            Width           =   930
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   4845
            TabIndex        =   16
            Top             =   345
            Width           =   960
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สาเหตุที่ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   720
            TabIndex        =   15
            Top             =   720
            Width           =   1245
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00E8EFE0&
         Height          =   1050
         Left            =   90
         TabIndex        =   41
         Top             =   3990
         Width           =   11535
         Begin EMS.SmartTextBox txtRecieveDate_N 
            Height          =   315
            Left            =   3090
            TabIndex        =   65
            TabStop         =   0   'False
            Top             =   420
            Width           =   1005
            _ExtentX        =   1773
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
         Begin EMS.SmartTextBox txtRecieveDate 
            Height          =   315
            Left            =   1800
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   420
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
         Begin EMS.SmartTextBox txtUsefulLife 
            Height          =   315
            Left            =   6060
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   420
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
            Left            =   6930
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   420
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUnitPrice 
            Height          =   315
            Left            =   8640
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   420
            Width           =   1080
            _ExtentX        =   1905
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
         Begin EMS.SmartTextBox txtUnitPrice_N 
            Height          =   315
            Left            =   10200
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   420
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ราคาต่อหน่วย"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   7590
            TabIndex        =   52
            Top             =   450
            Width           =   975
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่ตรวจรับ"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   780
            TabIndex        =   51
            Top             =   450
            Width           =   945
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2850
            TabIndex        =   50
            Top             =   450
            Width           =   195
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   6690
            TabIndex        =   49
            Top             =   450
            Width           =   195
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "อายุการใช้งาน(ปี)"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   4680
            TabIndex        =   48
            Top             =   450
            Width           =   1215
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   9900
            TabIndex        =   47
            Top             =   480
            Width           =   195
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   10
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdnotApprove 
      Caption         =   "ไม่อนุมัติให้ปรับปรุง"
      Height          =   375
      Left            =   5550
      TabIndex        =   9
      Top             =   6735
      Width           =   1815
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยันปรับปรุง"
      Height          =   375
      Left            =   3660
      TabIndex        =   7
      Top             =   6735
      Width           =   1815
   End
End
Attribute VB_Name = "frmACCS416"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS416"
Private Const SCREEN_ID = "ACCS416"
Private Const TITLE_NAME = "ยืนยันปรับปรุงสินทรัพย์ กลุ่มเครื่องจักรกล กรณีการซ่อมปรับปรุงสภาพ"

Private Const CALEN_REG_DOC = 0
Private Const CALEN_DOC_NO = 1
Private Const CALEN_RECIEVE = 2

Private Enum col
   C_RDOC_NO
   C_RDOC_DATE
   C_CLOSE_DATE
   C_COUNT
End Enum

Private pData() As String

Private mAdjBuildDocID As String

Private mRegDocID As String
Private mRegDocType As String

Private mDocStatus As String
Private mBuildID As String
Private mBuildNo As String
Private mBuildName As String
Private mUsefullife As String
Private mPrice As String
Private mUnitID As String
Private mReceiveDate As String
Private mUnitShortName As String
Private lngTmpRow As Long

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode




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

Private Sub cmdnotApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
'===============================================================
   If MsgBox(GetMsg(Confirmation, "ไม่อนุมัติให้ปรับปรุงสินทรัพย์"), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
'===============================================================
   If Not NoApproveDoc Then GoTo BEFORE_EXIT
'===============================================================
   If Not LoadOverHaul Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet
'===============================================================
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdnotApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS416s
   If Not mLock.lockUI Then
      Exit Sub
   End If

Set frm = New frmACCS416s

    frm.show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtHeadDoc_no.Text = frm.P_DOC_NO
   If Not LoadOverHaul Then GoTo BEFORE_EXIT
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
Dim frm As frmACCS416s
   If Not mLock.lockUI Then
      Exit Sub
   End If

Set frm = New frmACCS416s

   frm.show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtHeadDoc_no.Text = frm.P_DOC_NO
   If Not LoadOverHaul Then GoTo BEFORE_EXIT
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

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
'===============================================================
   If MsgBox(GetMsg(Confirmation, "" & TITLE_NAME), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
'===============================================================
   If Not ApproveDoc Then GoTo BEFORE_EXIT
'===============================================================
   If Not LoadOverHaul Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet
'===============================================================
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


   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"
   cmdSearchHeader.tag = "SEARCH"
   cmdApprove.tag = "APPROVE"
   cmdnotApprove.tag = "REJECT"

   Call LoadInterface
   Call SetTabIndex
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
   iMode = Initial
   Call InitGrid
   Call SetMode(Me, iMode)
   
'=================================================
   
   cmdApprove.Enabled = False
   cmdnotApprove.Enabled = False
'=================================================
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmACCS416 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function ApproveDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
ApproveDoc = False

   sServiceName = "E5_ConfAdjOverhaul"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_OVERHAUL_ID", txtHeadDoc_no.tag) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

ApproveDoc = True
BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveDoc")
   Err.Raise gErrhandler.LastErrNo, "ApproveDoc", gErrhandler.LastErrMsg
End Function

Private Function NoApproveDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
NoApproveDoc = False

   sServiceName = "A4_CancelAdjOverhaul"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ADJ_OVERHAUL_ID", txtHeadDoc_no.tag) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

NoApproveDoc = True
BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "NoApproveDoc")
   Err.Raise gErrhandler.LastErrNo, "ApproveDoc", gErrhandler.LastErrMsg
End Function

Private Sub txtHeadDoc_no_Change()
On Error GoTo ErrHandle

   
   Call ClearGrid
   Call ClearAll
   txtDoc_date.Text = ""
   txtHeadReason.Text = ""
   iMode = Initial
   cmdApprove.Enabled = False
   cmdnotApprove.Enabled = False
   lblStatus.Caption = "สถานะ : "
   Call SetMode(Me, iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtHeadDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtHeadDoc_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Len(Trim$(txtHeadDoc_no.Text)) = 0 Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่เอกสาร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
   End If
   
   If Not LoadOverHaul Then
      txtHeadDoc_no.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   Call SetButtonAfterGet
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtHeadDoc_no_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function validateData() As Boolean
On Error GoTo ErrHandle
   validateData = False

      If Len(txtHeadDoc_no.Text) <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่เอกสาร"), , vbExclamation)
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


Private Sub SetButtonAfterGet()
On Error GoTo ErrHandle
iMode = Ready
   Call SetMode(Me, iMode)
   cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
   cmdnotApprove.Enabled = cBoolTag(cmdApprove.tag)
   If mDocStatus <> A4_DOC_STATUS_S Then
      cmdApprove.Enabled = False
      cmdnotApprove.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonAfterGet")
   Err.Raise gErrhandler.LastErrNo, "SetButtonAfterGet", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   txtHeadDoc_no.tabIndex = Index
   Index = Index + 1
   cmdSearchHeader.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdApprove.tabIndex = Index
   Index = Index + 1
   cmdnotApprove.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   Index = Index + 1


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function LoadOverHaul() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim rowCount As Long
Dim i As Long
Dim cls As clsPipeData
Dim stmp As String
LoadOverHaul = False
   Set cls = New clsPipeData
   
   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A4_GetAdjOverhaul"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(txtHeadDoc_no.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   '=================================================
   '=== Header ===
   txtHeadDoc_no.tag = SASDGetValue(gSaSc, rcode, "ADJ_OVERHAUL_ID")
   txtDoc_date.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   txtHeadReason.Text = SASDGetValue(gSaSc, rcode, "REMARK")
   '=================================================
   '=== Detail ===
   txtOrg_id_fr.Text = Format_Org(SASDGetValue(gSaSc, rcode, "OWNER_ORG_FULLCODE"))
   txtOrg_name_fr.Text = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
   txtOrg_id_to.Text = Format_Org(SASDGetValue(gSaSc, rcode, "OVERHAUL_ORG_FULLCODE"))
   txtOrg_name_to.Text = SASDGetValue(gSaSc, rcode, "OVERHAUL_ORG_NAME")
   txtMech_no.Text = Format_Machine(SASDGetValue(gSaSc, rcode, "DOH_NO"))
   txtMech_name.Text = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   txtModel_name.Text = SASDGetValue(gSaSc, rcode, "EQ_MODEL_NAME")
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   '==================================================
   txtRecieveDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "USABLE_DATE_FROM"))
   stmp = SASDGetValue(gSaSc, rcode, "USABLE_DATE_TO")
   If stmp <> "" Then txtRecieveDate_N.Text = ThaiDate(stmp)
   txtUsefulLife.Text = SASDGetValue(gSaSc, rcode, "INCREASE_AGE_FROM")
   stmp = SASDGetValue(gSaSc, rcode, "INCREASE_AGE_TO")
   If stmp <> "" Then txtUsefulLife_N.Text = stmp
   txtUnitPrice.Text = Format_Number(SASDGetValue(gSaSc, rcode, "COST_FROM"))
   stmp = SASDGetValue(gSaSc, rcode, "COST_TO")
   If stmp <> "" Then txtUnitPrice_N.Text = Format_Number(stmp)
'    '==================================================
    stmp = SASDGetValue(gSaSc, rcode, "POST_ACC_DIFF")
   If stmp <> "" Then txtPostAccDiff.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "DEPREC_VALUE_O")
   If stmp <> "" Then txtDeprecValue_O.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "DEPREC_VALUE_N")
   If stmp <> "" Then txtDeprecValue_N.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "DEVALUE_ACCR_O")
   If stmp <> "" Then txtDeValueACCR_O.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "DEVALUE_ACCR_N")
   If stmp <> "" Then txtDeValueACCR_N.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "ASSET_NET_VALUE_O")
   If stmp <> "" Then txtAssetNetValue_O.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "ASSET_NET_VALUE_N")
   If stmp <> "" Then txtAssetNetValue_N.Text = Format_Number(stmp)
'   '==================================================
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   mDocStatus = SASDGetValue(gSaSc, rcode, "DOC_STATUS")

   Select Case mDocStatus
      Case "O"
         lblStatus.Caption = "สถานะ : จัดทำเอกสาร"
      Case "S"
         lblStatus.Caption = "สถานะ : ส่งข้อมูล (รอการยืนยัน)"
      Case "C"
         lblStatus.Caption = "สถานะ : ยืนยันปรับปรุงแล้ว"
      Case "N"
         lblStatus.Caption = "สถานะ : ไม่อนุมัติให้ปรับปรุง"
      Case Else:
         lblStatus.Caption = "สถานะ : "
   End Select

   rowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   ReDim pData(col.C_COUNT) As String
   With cls
  
      Call .init(gSaSc, ColumnPipe, rowCount, col.C_COUNT, rcode)
      Call .SetValue(col.C_RDOC_NO, "RDOC_NO")
      Call .SetValue(col.C_RDOC_DATE, "RDOC_DATE")
      Call .SetValue(col.C_CLOSE_DATE, "CLOSE_DATE")

   
      For i = 0 To rowCount - 1
         pData(col.C_RDOC_NO) = .GetValue(col.C_RDOC_NO)
         pData(col.C_RDOC_DATE) = ThaiDate(.GetValue(col.C_RDOC_DATE))
         pData(col.C_CLOSE_DATE) = ThaiDate(.GetValue(col.C_CLOSE_DATE))
         mCArray.Add pData
      Next i
   End With
mCGridEX.Rebind
LoadOverHaul = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadOverHaul")
   Err.Raise gErrhandler.LastErrNo, "LoadOverHaul", gErrhandler.LastErrMsg
End Function


Private Sub ClearAll()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtHeadDoc_no" Then obj.Text = ""
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 1
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = "__/__/____"
      End If
   Next obj
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearAll", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.6-01", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปิดงานซ่อม", 5, jgexAlignCenter)
   
   m_TotalWidth = 15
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
