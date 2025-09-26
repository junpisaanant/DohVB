VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS649 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7320
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7320
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายละเอียดการเสนอราคา"
      Height          =   4095
      Left            =   203
      TabIndex        =   33
      Top             =   2040
      Width           =   11415
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   855
         Left            =   45
         TabIndex        =   34
         Top             =   3180
         Width           =   11295
         Begin VB.CommandButton cmdEditGrid 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10170
            TabIndex        =   35
            Top             =   75
            Width           =   1110
         End
         Begin EMS.SmartTextBox txtPART_NAME 
            Height          =   315
            Left            =   2850
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   480
            Width           =   3225
            _ExtentX        =   5689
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
         Begin EMS.SmartTextBox txtQUANTITY 
            Height          =   315
            Left            =   5355
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   75
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   1
            MaxValue        =   999999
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
         Begin EMS.SmartTextBox txtMAKE_CODE 
            Height          =   315
            Left            =   1035
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   90
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtMAKE_NAME 
            Height          =   315
            Left            =   1635
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   90
            Width           =   3120
            _ExtentX        =   5503
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtPART_CODE 
            Height          =   315
            Left            =   1035
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   480
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999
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
         Begin EMS.SmartTextBox txtOFFER_PRICE 
            Height          =   315
            Left            =   7665
            TabIndex        =   41
            Top             =   75
            Width           =   1020
            _ExtentX        =   1799
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   24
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
         Begin EMS.SmartTextBox txtTOTAL_OFFER_PRICE 
            Height          =   315
            Left            =   8715
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   75
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   24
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
         Begin EMS.SmartTextBox txtDESCRIPTION 
            Height          =   315
            Left            =   945
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   90
            Width           =   3720
            _ExtentX        =   6562
            _ExtentY        =   556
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
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาที่เสนอ หน่วยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6165
            TabIndex        =   48
            Top             =   135
            Width           =   1455
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4815
            TabIndex        =   47
            Top             =   135
            Width           =   495
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   30
            TabIndex        =   46
            Top             =   540
            Width           =   960
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   45
            TabIndex        =   45
            Top             =   150
            Width           =   900
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียด"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   45
            TabIndex        =   44
            Top             =   150
            Width           =   810
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2580
         Left            =   120
         TabIndex        =   49
         TabStop         =   0   'False
         Top             =   240
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   4551
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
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
         FormatStyle(1)  =   "frmEMSS649.frx":0000
         FormatStyle(2)  =   "frmEMSS649.frx":015C
         FormatStyle(3)  =   "frmEMSS649.frx":020C
         FormatStyle(4)  =   "frmEMSS649.frx":02C0
         FormatStyle(5)  =   "frmEMSS649.frx":0398
         FormatStyle(6)  =   "frmEMSS649.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS649.frx":0530
      End
      Begin EMS.SmartTextBox txtTOTAL_COL_OFFER_PRICE 
         Height          =   315
         Left            =   9855
         TabIndex        =   50
         TabStop         =   0   'False
         Top             =   2865
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   3
         MaxValue        =   9999999
         MaxLength       =   24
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
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาที่เสนอ"
         Height          =   195
         Left            =   9000
         TabIndex        =   51
         Top             =   2925
         Width           =   825
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   3
      Top             =   6700
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   1455
      TabIndex        =   2
      Top             =   6700
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "ยืนยัน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   45
      TabIndex        =   1
      Top             =   6700
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   83
      TabIndex        =   0
      Top             =   -90
      Width           =   11655
      Begin EMS.SmartTextBox txtUpdateDatetime 
         Height          =   315
         Left            =   9720
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   6360
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
         Left            =   6435
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   6360
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
         Left            =   3750
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   6360
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
         Left            =   690
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   6360
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtTenderDate 
         Height          =   315
         Left            =   5270
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   300
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtTenderNo 
         Height          =   315
         Left            =   1630
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   300
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtSupplierName 
         Height          =   315
         Left            =   2490
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1680
         Width           =   5070
         _ExtentX        =   8943
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   9060
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   645
         Width           =   2360
         _ExtentX        =   4154
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtTenderName 
         Height          =   315
         Left            =   1630
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   640
         Width           =   5930
         _ExtentX        =   10451
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtSupplierCode 
         Height          =   315
         Left            =   1635
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   1680
         Width           =   825
         _ExtentX        =   1455
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   9999999
         MaxLength       =   12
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
      Begin EMS.SmartTextBox txtVAT 
         Height          =   315
         Left            =   11010
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   990
         Width           =   405
         _ExtentX        =   714
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin MSMask.MaskEdBox mskTenderTime 
         Height          =   315
         Left            =   6990
         TabIndex        =   26
         Top             =   300
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14737632
         Enabled         =   0   'False
         MaxLength       =   5
         Mask            =   "##.##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtVatType 
         Height          =   315
         Left            =   9060
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   990
         Width           =   1920
         _ExtentX        =   3387
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
         Left            =   1630
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   990
         Width           =   5930
         _ExtentX        =   10451
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtTenderPlace 
         Height          =   315
         Left            =   1630
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   1340
         Width           =   9800
         _ExtentX        =   17277
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานที่ประกวดราคา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   145
         TabIndex        =   32
         Top             =   1400
         Width           =   1410
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   750
         TabIndex        =   30
         Top             =   1050
         Width           =   810
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   11445
         TabIndex        =   27
         Top             =   1050
         Width           =   120
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทภาษี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8130
         TabIndex        =   25
         Top             =   1050
         Width           =   855
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อโครงการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   750
         TabIndex        =   22
         Top             =   700
         Width           =   810
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิง พ.1-01 เลขที่ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7635
         TabIndex        =   20
         Top             =   700
         Width           =   1350
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เสนอราคา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   735
         TabIndex        =   18
         Top             =   1740
         Width           =   825
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่โครงการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   585
         TabIndex        =   16
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4620
         TabIndex        =   15
         Top             =   360
         Width           =   585
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เวลา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6540
         TabIndex        =   14
         Top             =   360
         Width           =   330
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5640
         TabIndex        =   11
         Top             =   6420
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8730
         TabIndex        =   10
         Top             =   6420
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2985
         TabIndex        =   9
         Top             =   6420
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   165
         TabIndex        =   8
         Top             =   6420
         Width           =   855
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS649"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSS649"
Private Const FORM_TITLE = "รายละเอียดการประกวดราคา"
Private Const SCREEN_ID = "EMSS649"
Private mSCREEN_NO As String

'Private tender_service As clsTender_DAO
'Private tender_data As clsTender_DTO

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mParentForm As Form

Private tender_r_row As Integer
Private m_CREATE_USER As String
Private m_CREATE_DTM As String
Private m_UPDATE_USER As String
Private m_UPDATE_DTM As String
Private m_TENDER_NO As String
Private m_TENDER_DATE As String
Private m_TENDER_TIME As String
Private m_TENDER_NAME As String
Private m_TENDER_PLACE As String
Private m_REMARK As String
Private m_F101_NO As String
Private m_SUPPLIER_CODE As String
Private m_SUPPLIER_NAME As String
Private m_VAT_TYPE As String
Private m_VAT_RATE As String

Private blnCommit As Boolean
Private blnNoArrear As Boolean
Private blnDataSave As Boolean
Private blnDataChange As Boolean
Private blnFromEditPrice As Boolean

Private Enum GRID_DATA
   COL_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_SHORT_NAME
   COL_PART_CODE
   COL_PART_NAME
   COL_OFFER_PRICE
   COL_TOTAL_OFFER_PRICE
   COL_F122_ID
   COL_SUPPLIER_ID
   COL_SUPPLIER_CODE
   COL_SUPPLIER_NAME
   COL_VAT_TYPE
   COL_VATE_RATE
   COL_PART_ID
   COL_MAKE_ID
   COL_MAKE_CODE
   COL_MAKE_NAME
   COL_UNIT_ID
   COL_UNIT_CODE
   COL_COUNT
End Enum

Private Enum TYPE_UI
   All = 0
   GRID_SELECT
End Enum

Private Enum TENDER_UPDATE
   COL_F101_D_ID = 0
   COL_OFFER_AMT
   COL_QUANTITY
   COL_COUNT
End Enum

Public Property Let SET_PARENT_FORM(ByVal val As Form)
   Set mParentForm = val
End Property

Public Property Get GET_SAVE() As Boolean
   GET_SAVE = blnCommit
End Property

Public Property Get GET_NO_ARREAR() As Boolean
   GET_NO_ARREAR = blnNoArrear
End Property

Public Property Get GET_TENDER_R_ROW() As Integer
   GET_TENDER_R_ROW = tender_r_row
End Property

Public Property Let SET_TENDER_R_ROW(ByVal val As Integer)
   tender_r_row = val
End Property

Public Property Get GET_BLN_EDIT_PRICE() As Boolean
   GET_BLN_EDIT_PRICE = blnFromEditPrice
End Property

Public Property Let SET_BLN_EDIT_PRICE(ByVal val As Boolean)
   blnFromEditPrice = val
End Property

Public Property Let CREATE_USER(val As String)
   m_CREATE_USER = val
End Property

Public Property Let CREATE_DTM(val As String)
   m_CREATE_DTM = val
End Property

Public Property Let UPDATE_USER(val As String)
   m_UPDATE_USER = val
End Property

Public Property Let UPDATE_DTM(val As String)
   m_UPDATE_DTM = val
End Property

Public Property Let TENDER_NO(ByVal val As String)
   m_TENDER_NO = val
End Property

Public Property Let TENDER_DATE(ByVal val As String)
   m_TENDER_DATE = val
End Property

Public Property Let TENDER_TIME(ByVal val As String)
   m_TENDER_TIME = val
End Property

Public Property Let TENDER_NAME(ByVal val As String)
   m_TENDER_NAME = val
End Property

Public Property Let TENDER_PLACE(ByVal val As String)
   m_TENDER_PLACE = val
End Property

Public Property Let REMARK(ByVal val As String)
   m_REMARK = val
End Property

Public Property Let F101_NO(ByVal val As String)
   m_F101_NO = val
End Property

Public Property Let SUPPLIER_CODE(ByVal val As String)
   m_SUPPLIER_CODE = val
End Property

Public Property Let supplier_name(ByVal val As String)
   m_SUPPLIER_NAME = val
End Property

Public Property Let VAT_TYPE(ByVal val As String)
   m_VAT_TYPE = val
End Property

Public Property Let VAT_RATE(ByVal val As String)
   m_VAT_RATE = val
End Property

'Public Property Get GET_TENDER_DATA() As clsTender_DTO
'   Set GET_TENDER_DATA = tender_data
'End Property
'
'Public Property Let SET_TENDER_DATA(ByVal val As clsTender_DTO)
'   Set tender_data = val
'End Property

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = SCREEN_ID
   Me.tag = mSCREEN_NO
   Call InitForm_Style(Me, True, True, True)
   
'   Set tender_service = New clsTender_DAO
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   
   Call InitGrid
   Call LoadControl
   Call SETUI
   Call SetEnableUI
'   Call CalculateTotal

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

Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter) 'NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight) 'QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 2, jgexAlignLeft) 'UNIT_SHORT_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignLeft) 'PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการพัสดุ", 11, jgexAlignLeft) 'PART_NAME
      
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เสนอ", 4, jgexAlignRight) 'OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เสนอ (รวม) ", 5, jgexAlignRight) 'TOTAL_OFFER_PRICE

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F122_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_CODE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VAT_TYPE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VATE_RATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'PART_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_ID
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT_CODE
   
   m_TotalWidth = 31

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(GRID_DATA.COL_COUNT + 3)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   lblData(0).Visible = True
   txtMAKE_CODE.Visible = True
   txtMAKE_NAME.Visible = True
   Label13.Visible = True
   txtPART_CODE.Visible = True
   txtPART_NAME.Visible = True
   lblData(1).Visible = False
   txtDESCRIPTION.Visible = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub InitGrid()
'On Error GoTo ErrHandle
'   Dim m_ColCount As Long
'   Dim m_GXColumns() As GXColumn
'   Dim m_TotalWidth As Long
'
'   Call Grid_Init_Default(grdData, False, True, True)
'
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 10, jgexAlignCenter)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 15, jgexAlignRight)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 15, jgexAlignLeft)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการพิจารณา", 40, jgexAlignLeft)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ", 20, jgexAlignRight)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'
'   Select Case gCurrAppPartType
'      Case gAppType.App_Part_Type_E
'         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'
'      Case gAppType.App_Part_Type_P
'         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
'   End Select
'
'   m_TotalWidth = 100
'
'   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
'
'   Select Case gCurrAppPartType
'      Case gAppType.App_Part_Type_E
'         Call mCArray.init(GRID_DATA_E.COL_COUNT)
'
'      Case gAppType.App_Part_Type_P
'         Call mCArray.init(GRID_DATA_P.COL_COUNT)
'
'      Case gAppType.App_Part_Type_S
'         Call mCArray.init(GRID_DATA_S.COL_COUNT)
'   End Select
'
'   Call mCGridEx.InitObject(grdData, mCArray, , False)
'
'   mCGridEx.AutoSortColumn = False
'   mCGridEx.NotColumnResize = True
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
'   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
'End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim tabIndex As Integer
   Dim txtPos As Double
   
   grdData.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   txtOFFER_PRICE.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdEditGrid.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdSave.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdCancel.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdExit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   grdData.TabStop = True

   txtOFFER_PRICE.TabStop = True
   
   cmdEditGrid.TabStop = True
   cmdSave.TabStop = True
   cmdCancel.TabStop = True
   cmdExit.TabStop = True
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
'         lblAsset.Visible = False
'         lblOffEq.Visible = False
'         txtAssetEqCode.Visible = False
'         txtAssetEqName.Visible = False
         
      Case gAppType.App_Part_Type_P
'         lblEq.Visible = False
         
      Case gAppType.App_Part_Type_S
'         lblAsset.Visible = False
'         lblEq.Visible = False
'         lblOffEq.Visible = False
'         txtOffEqTypeCode.Visible = False
'         txtOffEqTypeName.Visible = False
'         txtAssetEqCode.Visible = False
'         txtAssetEqName.Visible = False
         
'         txtOrderDetail.Multiline = True
'         txtOrderDetail.Height = 750
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub EditRowData()
On Error GoTo ErrHandle

   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

'   mCArray.data(grdData.row, GRID_DATA.COL_OFFER_AMT) = Format_Number(txtOffer.Text)
'   mCArray.data(grdData.row, GRID_DATA.COL_TOT_OFFER_AMT) = UnFormat_Number(txtTotOffer.Text)
   
   mCGridEx.RefreshRowIndex (grdData.row)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditRowData")
   Err.Raise gErrhandler.LastErrNo, "EditRowData", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateTotal()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim totOfferAmt As Double
   
   For i = 1 To mCArray.ItemCount
      totOfferAmt = totOfferAmt + val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOTAL_OFFER_PRICE)))
   Next
   
'   txtTotOfferAmt.Text = Format_Number(totOfferAmt)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotal")
   Err.Raise gErrhandler.LastErrNo, "CalculateTotal", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim pData(TENDER_UPDATE.COL_COUNT) As String
   
'   tender_data.SET_REC_COUNT = mCArray.ItemCount
   
   For i = 1 To mCArray.ItemCount
'      Select Case gCurrAppPartType
'         Case gAppType.App_Part_Type_E
'            pData(TENDER_UPDATE.COL_F101_D_ID) = pData(TENDER_UPDATE.COL_F101_D_ID) & _
'            mCArray.data(i, GRID_DATA_E.COL_F101_D_ID) & "|"
'
'         Case gAppType.App_Part_Type_P
'            pData(TENDER_UPDATE.COL_F101_D_ID) = pData(TENDER_UPDATE.COL_F101_D_ID) & _
'            mCArray.data(i, GRID_DATA_P.COL_F101_P_ID) & "|"
'
'         Case gAppType.App_Part_Type_S
'            pData(TENDER_UPDATE.COL_F101_D_ID) = pData(TENDER_UPDATE.COL_F101_D_ID) & _
'            mCArray.data(i, GRID_DATA_S.COL_F101_S_ID) & "|"
'      End Select
         
'      pData(TENDER_UPDATE.COL_OFFER_AMT) = pData(TENDER_UPDATE.COL_OFFER_AMT) & _
'      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_OFFER_AMT)) & "|"
'
'      pData(TENDER_UPDATE.COL_QUANTITY) = pData(TENDER_UPDATE.COL_QUANTITY) & _
'      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY), 0) & "|"
   Next
   
'   tender_data.SET_F101_D_ID = pData(TENDER_UPDATE.COL_F101_D_ID)
'   tender_data.SET_OFFER_AMT = pData(TENDER_UPDATE.COL_OFFER_AMT)
'   tender_data.SET_OFFER_AMT_NOVAT = pData(TENDER_UPDATE.COL_OFFER_AMT)
'   tender_data.SET_QUANTITY = pData(TENDER_UPDATE.COL_QUANTITY)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SETUI(Optional ByVal typeUI As TYPE_UI = All)
On Error GoTo ErrHandle

'   If tender_data Is Nothing Then GoTo BEFORE_EXIT

   Dim i As Integer
   Dim pData() As String
   Dim tmpData() As String

   ReDim pData(GRID_DATA.COL_COUNT) As String

'   Select Case gCurrAppPartType
'      Case gAppType.App_Part_Type_E
'         ReDim pData(GRID_DATA_E.COL_COUNT) As String
'
'      Case gAppType.App_Part_Type_P
'         ReDim pData(GRID_DATA_P.COL_COUNT) As String
'
'      Case gAppType.App_Part_Type_S
'         ReDim pData(GRID_DATA_S.COL_COUNT) As String
'   End Select

   Select Case typeUI
      Case All
         txtTenderNo.Text = m_TENDER_NO
         txtTenderDate.Text = m_TENDER_DATE
         mskTenderTime.Text = IIf(m_TENDER_TIME <> "", m_TENDER_TIME, gConstMskTime)
         txtTenderName.Text = m_TENDER_NAME
         txtTenderPlace.Text = m_TENDER_PLACE
         txtRemark.Text = m_REMARK
         txtF101No.Text = m_F101_NO
         txtSupplierCode.Text = m_SUPPLIER_CODE
         txtSupplierName.Text = m_SUPPLIER_NAME
         txtVatType.Text = m_VAT_TYPE
         txtVat.Text = m_VAT_RATE

         mCArray.Clear

         pData(GRID_DATA.COL_ORDER_NO) = Format_Number("1", 0, , True)
         pData(GRID_DATA.COL_PART_ID) = "193410"
         pData(GRID_DATA.COL_PART_CODE) = "17206"
         pData(GRID_DATA.COL_PART_NAME) = "LUBRICANT NOZZLE DISTRIBUTOR (หัวจ่ายน้ำมัน)"
         pData(GRID_DATA.COL_MAKE_ID) = "788"
         pData(GRID_DATA.COL_MAKE_CODE) = "6000"
         pData(GRID_DATA.COL_MAKE_NAME) = "PRESSOL"
         pData(GRID_DATA.COL_UNIT_ID) = "2"
         pData(GRID_DATA.COL_UNIT_CODE) = "ST"
         pData(GRID_DATA.COL_UNIT_SHORT_NAME) = "ชุด"
         pData(GRID_DATA.COL_F122_ID) = "1388"

         pData(GRID_DATA.COL_QUANTITY) = Format_Number("3", 0)
         pData(GRID_DATA.COL_OFFER_PRICE) = Format_Number("100")
         pData(GRID_DATA.COL_TOTAL_OFFER_PRICE) = Format_Number("300")
         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT

         pData(GRID_DATA.COL_ORDER_NO) = Format_Number("2", 0, , True)
         pData(GRID_DATA.COL_PART_ID) = "193413"
         pData(GRID_DATA.COL_PART_CODE) = "1319B"
         pData(GRID_DATA.COL_PART_NAME) = "GREASE HANDLES(หัวอัดจาระบี)"
         pData(GRID_DATA.COL_MAKE_ID) = "788"
         pData(GRID_DATA.COL_MAKE_CODE) = "6000"
         pData(GRID_DATA.COL_MAKE_NAME) = "PRESSOL"
         pData(GRID_DATA.COL_UNIT_ID) = "2"
         pData(GRID_DATA.COL_UNIT_CODE) = "ST"
         pData(GRID_DATA.COL_UNIT_SHORT_NAME) = "ชุด"
         pData(GRID_DATA.COL_F122_ID) = "1388"

         pData(GRID_DATA.COL_QUANTITY) = Format_Number("1", 0)
         pData(GRID_DATA.COL_OFFER_PRICE) = Format_Number("200")
         pData(GRID_DATA.COL_TOTAL_OFFER_PRICE) = Format_Number("200")
         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT

         pData(GRID_DATA.COL_ORDER_NO) = Format_Number("3", 0, , True)
         pData(GRID_DATA.COL_PART_ID) = "193414"
         pData(GRID_DATA.COL_PART_CODE) = "763-HD-10"
         pData(GRID_DATA.COL_PART_NAME) = "CHASSIS OIL PUMP"
         pData(GRID_DATA.COL_MAKE_ID) = "788"
         pData(GRID_DATA.COL_MAKE_CODE) = "6000"
         pData(GRID_DATA.COL_MAKE_NAME) = "PRESSOL"
         pData(GRID_DATA.COL_UNIT_ID) = "2"
         pData(GRID_DATA.COL_UNIT_CODE) = "ST"
         pData(GRID_DATA.COL_UNIT_SHORT_NAME) = "ชุด"
         pData(GRID_DATA.COL_F122_ID) = "1388"

         pData(GRID_DATA.COL_QUANTITY) = Format_Number("1", 0)
         pData(GRID_DATA.COL_OFFER_PRICE) = Format_Number("300")
         pData(GRID_DATA.COL_TOTAL_OFFER_PRICE) = Format_Number("300")
         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT

         pData(GRID_DATA.COL_ORDER_NO) = Format_Number("4", 0, , True)
         pData(GRID_DATA.COL_PART_ID) = "193411"
         pData(GRID_DATA.COL_PART_CODE) = "787-HD-10"
         pData(GRID_DATA.COL_PART_NAME) = "MOTOR OIL PUMP"
         pData(GRID_DATA.COL_MAKE_ID) = "788"
         pData(GRID_DATA.COL_MAKE_CODE) = "6000"
         pData(GRID_DATA.COL_MAKE_NAME) = "PRESSOL"
         pData(GRID_DATA.COL_UNIT_ID) = "2"
         pData(GRID_DATA.COL_UNIT_CODE) = "ST"
         pData(GRID_DATA.COL_UNIT_SHORT_NAME) = "ชุด"
         pData(GRID_DATA.COL_F122_ID) = "1388"

         pData(GRID_DATA.COL_QUANTITY) = Format_Number("3", 0)
         pData(GRID_DATA.COL_OFFER_PRICE) = Format_Number("400")
         pData(GRID_DATA.COL_TOTAL_OFFER_PRICE) = Format_Number("1200")
         If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT



'         For i = 1 To tender_data.GET_ARRAY_D.ItemCount
'            If Not tender_data.GetRowDataDetail(1, tmpData, i) Then GoTo BEFORE_EXIT
'
'            pData(GRID_DATA.COL_TENDER_ORDER_NO) = Format_Number(tmpData(LST_TENDERD.COL_TENDER_ORDER_NO), 0)
'            pData(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(LST_TENDERD.COL_QUANTITY), 0, , True)
'            pData(GRID_DATA.COL_OFFER_AMT) = Format_Number(tmpData(LST_TENDERD.COL_OFFER_PRICE), , , True)
'            pData(GRID_DATA.COL_TOT_OFFER_AMT) = Format_Number(tmpData(LST_TENDERD.COL_TOT_OFFER_PRICE), , , True)
'
'            Select Case gCurrAppPartType
'               Case gAppType.App_Part_Type_E
'                  pData(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(LST_TENDERD_E.COL_ORDER_DETAIL) <> "", tmpData(LST_TENDERD_E.COL_ORDER_DETAIL), tmpData(LST_TENDERD_E.COL_EQ_TYPE_NAME))
'                  pData(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_TENDERD_E.COL_UNIT_NAME)
'
'                  pData(GRID_DATA_E.COL_UNIT_ID) = tmpData(LST_TENDERD_E.COL_UNIT_ID)
'                  pData(GRID_DATA_E.COL_ORDER_DETAIL) = tmpData(LST_TENDERD_E.COL_ORDER_DETAIL)
'                  pData(GRID_DATA_E.COL_F101_D_ID) = tmpData(LST_TENDERD_E.COL_F101_D_ID)
'                  pData(GRID_DATA_E.COL_EQ_TYPE_CODE) = tmpData(LST_TENDERD_E.COL_EQ_TYPE_CODE)
'                  pData(GRID_DATA_E.COL_EQ_TYPE_NAME) = tmpData(LST_TENDERD_E.COL_EQ_TYPE_NAME)
'
'               Case gAppType.App_Part_Type_P
'                  pData(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(LST_TENDERD_P.COL_ORDER_DETAIL) <> "", tmpData(LST_TENDERD_P.COL_ORDER_DETAIL), tmpData(LST_TENDERD_P.COL_ASSET_OFF_EQ_NAME))
'                  pData(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_TENDERD_P.COL_UNIT_NAME)
'
'                  pData(GRID_DATA_P.COL_F101_P_ID) = tmpData(LST_TENDERD_P.COL_F101_P_ID)
'                  pData(GRID_DATA_P.COL_UNIT_ID) = tmpData(LST_TENDERD_E.COL_UNIT_ID)
'                  pData(GRID_DATA_P.COL_ORDER_DETAIL) = tmpData(LST_TENDERD_E.COL_ORDER_DETAIL)
'                  pData(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = tmpData(LST_TENDERD_P.COL_ASSET_OFF_EQ_ID)
'                  pData(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = tmpData(LST_TENDERD_P.COL_ASSET_OFF_EQ_CODE)
'                  pData(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = tmpData(LST_TENDERD_P.COL_ASSET_OFF_EQ_NAME)
'                  pData(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = tmpData(LST_TENDERD_P.COL_OFF_EQ_TYPE_CODE)
'                  pData(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = tmpData(LST_TENDERD_P.COL_OFF_EQ_TYPE_NAME)
'
'               Case gAppType.App_Part_Type_S
'                  pData(GRID_DATA.COL_ORDER_DETAIL_GRID) = tmpData(LST_TENDERD_S.COL_SERVICE_DESC)
'                  pData(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_TENDERD_S.COL_UNIT)
'
'                  pData(GRID_DATA_S.COL_F101_S_ID) = tmpData(LST_TENDERD_S.COL_F101_S_ID)
'                  pData(GRID_DATA_S.COL_OFF_EQ_ID) = tmpData(LST_TENDERD_S.COL_OFF_EQ_ID)
'                  pData(GRID_DATA_S.COL_SERVICE_DESC) = tmpData(LST_TENDERD_S.COL_SERVICE_DESC)
'            End Select
'
'            If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT
'         Next

         mCGridEx.Rebind

         txtCreateUser.Text = m_CREATE_USER
         txtCreateDatetime.Text = m_CREATE_DTM
         txtUpdateUser.Text = m_UPDATE_USER
         txtUpdateDatetime.Text = m_UPDATE_DTM

         Call SETUI(GRID_SELECT)

      Case GRID_SELECT
         If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
         
         Dim rowSelect As Integer
         
         rowSelect = grdData.row
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
'               txtOrderDetail.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_ORDER_DETAIL)
'               txtOffEqTypeCode.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_TYPE_CODE)
'               txtOffEqTypeName.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_TYPE_NAME)
            
            Case gAppType.App_Part_Type_P
'               txtOrderDetail.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ORDER_DETAIL)
'               txtOffEqTypeCode.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_TYPE_CODE)
'               txtOffEqTypeName.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_TYPE_NAME)
'               txtAssetEqCode.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ASSET_OFF_EQ_CODE)
'               txtAssetEqName.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ASSET_OFF_EQ_NAME)
            
            Case gAppType.App_Part_Type_S
'               txtOrderDetail.Text = mCArray.data(rowSelect, GRID_DATA_S.COL_SERVICE_DESC)
         End Select
         
 '         txtUnitName.Text = mCArray.data(rowSelect, GRID_DATA.COL_UNIT_NAME)
         txtMAKE_CODE.Text = mCArray.data(rowSelect, GRID_DATA.COL_MAKE_CODE)
         txtMAKE_NAME.Text = mCArray.data(rowSelect, GRID_DATA.COL_MAKE_NAME)
         txtPART_CODE.Text = mCArray.data(rowSelect, GRID_DATA.COL_PART_CODE)
         txtPART_NAME.Text = mCArray.data(rowSelect, GRID_DATA.COL_PART_NAME)
         txtQUANTITY.Text = mCArray.data(rowSelect, GRID_DATA.COL_QUANTITY)
         
         txtOFFER_PRICE.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_OFFER_PRICE))
         txtTOTAL_OFFER_PRICE.Text = Format_Number(mCArray.data(rowSelect, GRID_DATA.COL_TOTAL_OFFER_PRICE))
         txtTOTAL_COL_OFFER_PRICE.Text = Format_Number("2000")
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub CheckFlagArrear()
On Error GoTo ErrHandle

   Dim i As Integer
   
   blnNoArrear = True
   
   For i = 1 To mCArray.ItemCount
      If val(mCArray.data(i, GRID_DATA.COL_OFFER_PRICE)) = 0 Then
         blnNoArrear = False
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFlagArrear")
   Err.Raise gErrhandler.LastErrNo, "SetFlagArrear", gErrhandler.LastErrMsg
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   
   Validate = False
   
   Dim i As Integer
   Dim haveNoArrear As Boolean
   
   haveNoArrear = True
   
   For i = 1 To mCArray.ItemCount
      If val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_OFFER_PRICE))) = 0 Then
         haveNoArrear = False
      End If
   Next
   
   If Not haveNoArrear Then
      If MsgBox("มีรายการที่ยังไม่ได้ระบุราคาเสนอ ต้องการยืนยันการแก้ไขราคาหรือไม่", _
                 vbYesNo + vbQuestion + vbDefaultButton2, _
                 MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle

   ValidateDetail = False

'   If Not AccValidate_Number(txtOffer.Text, lblOffer.Caption, True, False) Then
'      mLock.UnlockUI
'      If txtOffer.Enabled And txtOffer.Visible Then
'         txtOffer.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
'   If UnFormat_Number(txtOffer.Text) <> _
'      UnFormat_Number(tender_data.GET_ARRAY_D.data(grdData.row, GRID_DATA.COL_OFFER_AMT)) Then
'      blnDataChange = True
'      blnDataSave = False
'   Else
'      blnDataChange = False
'   End If
   
   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Sub ExitForm()
On Error GoTo ErrHandle
   
   RaiseEvent UnloadForm
   
   If Not mParentForm Is Nothing Then
      mParentForm.Show
   End If
   
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExitForm")
   Err.Raise gErrhandler.LastErrNo, "ExitForm", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableUI()
On Error GoTo ErrHandle

   txtOFFER_PRICE.Enabled = blnFromEditPrice
   
   cmdEditGrid.Enabled = blnFromEditPrice
   
   cmdSave.Enabled = False
   cmdCancel.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableUI")
   Err.Raise gErrhandler.LastErrNo, "SetEnableUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   Call EditRowData
   Call CalculateTotal
   
   cmdSave.Enabled = True
   cmdCancel.Enabled = True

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate Then GoTo BEFORE_EXIT
   
   Call GetUI
   
'   If Not tender_service.UpdTenderD(tender_data) Then GoTo BEFORE_EXIT
   
'   tender_data.SET_OFFER_AMT = UnFormat_Number(txtTotOfferAmt.Text)
   
   blnCommit = True
   blnDataSave = True
   
   cmdSave.Enabled = False
   cmdCancel.Enabled = False
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

'   If Not tender_service.LstTenderD(tender_data) Then GoTo BEFORE_EXIT
   Call SETUI
   Call CalculateTotal
   
   blnDataChange = False
   
   cmdSave.Enabled = False
   cmdCancel.Enabled = False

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

Private Sub txtOffer_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If txtOFFER_PRICE.Text <> "" And txtQUANTITY.Text <> "" Then
      txtTOTAL_OFFER_PRICE.Text = Format_Number(val(UnFormat_Number(txtOFFER_PRICE.Text)) * _
                                    val(UnFormat_Number(txtQUANTITY.Text)))
   Else
      txtTOTAL_OFFER_PRICE.Text = ""
   End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOffer_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SETUI(GRID_SELECT)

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If blnDataChange And Not blnDataSave Then
      Call MsgBox("กรุณา ยืนยัน/ยกเลิก รายการก่อน" _
                  , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   Call CheckFlagArrear
   Call ExitForm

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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing

'   Set tender_service = Nothing
'   Set tender_data = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
