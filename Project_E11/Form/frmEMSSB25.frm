VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB25 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7725
   ClientLeft      =   1710
   ClientTop       =   1380
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7725
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraS 
      BackColor       =   &H00E8EFE0&
      Caption         =   "รายการสั่งจ้าง"
      Height          =   3435
      Left            =   120
      TabIndex        =   139
      Top             =   2760
      Width           =   11415
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Height          =   1485
         Left            =   30
         TabIndex        =   140
         Top             =   2280
         Width           =   11325
         Begin VB.CommandButton cmdEditDetailS 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9855
            TabIndex        =   141
            Top             =   780
            Width           =   1440
         End
         Begin EMS.SmartTextBox txtUnitNameS 
            Height          =   315
            Left            =   8835
            TabIndex        =   142
            TabStop         =   0   'False
            Top             =   420
            Width           =   990
            _ExtentX        =   1746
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
         Begin EMS.SmartTextBox txtQuantityS 
            Height          =   315
            Left            =   6810
            TabIndex        =   143
            TabStop         =   0   'False
            Top             =   420
            Width           =   1500
            _ExtentX        =   2646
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
         Begin EMS.SmartTextBox txtPriceS 
            Height          =   315
            Left            =   6810
            TabIndex        =   144
            Top             =   780
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtTotPriceS 
            Height          =   315
            Left            =   8325
            TabIndex        =   145
            TabStop         =   0   'False
            Top             =   780
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtTotAmtNoVatS 
            Height          =   315
            Left            =   9825
            TabIndex        =   146
            TabStop         =   0   'False
            Top             =   60
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtOrderDetailS 
            Height          =   705
            Left            =   1605
            TabIndex        =   147
            TabStop         =   0   'False
            Top             =   60
            Width           =   3795
            _ExtentX        =   6694
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            LockedBorderColor=   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtTotAmtS 
            Height          =   315
            Left            =   6810
            TabIndex        =   148
            TabStop         =   0   'False
            Top             =   60
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999999999.99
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
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วย"
            Height          =   195
            Left            =   8310
            TabIndex        =   154
            Top             =   420
            Width           =   465
         End
         Begin VB.Label Label40 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาสินค้า"
            Height          =   195
            Left            =   5745
            TabIndex        =   153
            Top             =   60
            Width           =   1005
         End
         Begin VB.Label Label39 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมราคาจริง"
            Height          =   195
            Left            =   8730
            TabIndex        =   152
            Top             =   60
            Width           =   1005
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายการสิ่งของ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   480
            TabIndex        =   151
            Top             =   60
            Width           =   1050
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6195
            TabIndex        =   150
            Top             =   420
            Width           =   555
         End
         Begin VB.Label lblPriceS 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาจริง หน่วยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5295
            TabIndex        =   149
            Top             =   780
            Width           =   1455
         End
      End
      Begin GridEX20.GridEX grdDataS 
         Height          =   2025
         Left            =   60
         TabIndex        =   155
         Top             =   240
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   3572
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
         FormatStyle(1)  =   "frmEMSSB25.frx":0000
         FormatStyle(2)  =   "frmEMSSB25.frx":015C
         FormatStyle(3)  =   "frmEMSSB25.frx":020C
         FormatStyle(4)  =   "frmEMSSB25.frx":02C0
         FormatStyle(5)  =   "frmEMSSB25.frx":0398
         FormatStyle(6)  =   "frmEMSSB25.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB25.frx":0530
      End
   End
   Begin VB.Frame fraE 
      BackColor       =   &H00E8EFE0&
      Caption         =   "รายการสั่งซื้อ"
      Height          =   3855
      Left            =   120
      TabIndex        =   99
      Top             =   2340
      Width           =   11415
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Height          =   1485
         Left            =   30
         TabIndex        =   100
         Top             =   2280
         Width           =   11325
         Begin VB.CommandButton cmdEqModelCode 
            Caption         =   "..."
            Height          =   310
            Left            =   2370
            TabIndex        =   130
            Top             =   1140
            Width           =   375
         End
         Begin VB.CommandButton cmdEqMakeCode 
            Caption         =   "..."
            Height          =   315
            Left            =   2370
            TabIndex        =   129
            Top             =   780
            Width           =   375
         End
         Begin EMS.SmartTextBox txtCountryE 
            Height          =   315
            Left            =   6810
            TabIndex        =   119
            Top             =   1140
            Width           =   1500
            _ExtentX        =   2646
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
         Begin VB.CommandButton cmdEditDetailE 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9855
            TabIndex        =   102
            Top             =   780
            Width           =   1440
         End
         Begin EMS.SmartTextBox txtUnitNameE 
            Height          =   315
            Left            =   8835
            TabIndex        =   101
            TabStop         =   0   'False
            Top             =   420
            Width           =   990
            _ExtentX        =   1746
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
         Begin EMS.SmartTextBox txtQuantityE 
            Height          =   315
            Left            =   6810
            TabIndex        =   103
            TabStop         =   0   'False
            Top             =   420
            Width           =   1500
            _ExtentX        =   2646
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
         Begin EMS.SmartTextBox txtPriceE 
            Height          =   315
            Left            =   6810
            TabIndex        =   104
            Top             =   780
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtTotPriceE 
            Height          =   315
            Left            =   8325
            TabIndex        =   105
            TabStop         =   0   'False
            Top             =   780
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Left            =   1605
            TabIndex        =   106
            TabStop         =   0   'False
            Top             =   420
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            LockedBorderColor=   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   5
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Left            =   2355
            TabIndex        =   107
            TabStop         =   0   'False
            Top             =   420
            Width           =   3045
            _ExtentX        =   5371
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            LockedBorderColor=   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtTotAmtNoVatE 
            Height          =   315
            Left            =   9825
            TabIndex        =   108
            TabStop         =   0   'False
            Top             =   60
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtOrderDetailE 
            Height          =   315
            Left            =   1605
            TabIndex        =   109
            TabStop         =   0   'False
            Top             =   60
            Width           =   3795
            _ExtentX        =   6694
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            LockedBorderColor=   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtTotAmtE 
            Height          =   315
            Left            =   6810
            TabIndex        =   110
            TabStop         =   0   'False
            Top             =   60
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtEqMakeName 
            Height          =   315
            Left            =   2760
            TabIndex        =   134
            TabStop         =   0   'False
            Top             =   780
            Width           =   2645
            _ExtentX        =   4657
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            LockedBorderColor=   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtEqModelName 
            Height          =   315
            Left            =   2760
            TabIndex        =   135
            TabStop         =   0   'False
            Top             =   1140
            Width           =   2645
            _ExtentX        =   4657
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            LockedBorderColor=   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtEqMakeCode 
            Height          =   315
            Left            =   1620
            TabIndex        =   128
            Top             =   780
            Width           =   730
            _ExtentX        =   1296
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
         Begin EMS.SmartTextBox txtEqModelCode 
            Height          =   315
            Left            =   1620
            TabIndex        =   133
            Top             =   1140
            Width           =   730
            _ExtentX        =   1296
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
         Begin VB.Label lblEqModel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสรุ่นเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   132
            Top             =   1140
            Width           =   1410
         End
         Begin VB.Label lblEqMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   30
            TabIndex        =   131
            Top             =   780
            Width           =   1500
         End
         Begin VB.Label lblCountry 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเทศที่ผลิต"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5775
            TabIndex        =   120
            Top             =   1140
            Width           =   975
         End
         Begin VB.Label lblPriceE 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาจริง หน่วยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5295
            TabIndex        =   117
            Top             =   780
            Width           =   1455
         End
         Begin VB.Label Label38 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6195
            TabIndex        =   116
            Top             =   420
            Width           =   555
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายการสิ่งของ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   480
            TabIndex        =   115
            Top             =   60
            Width           =   1050
         End
         Begin VB.Label Label36 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   330
            TabIndex        =   114
            Top             =   420
            Width           =   1200
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมราคาจริง"
            Height          =   195
            Left            =   8730
            TabIndex        =   113
            Top             =   60
            Width           =   1005
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาสินค้า"
            Height          =   195
            Left            =   5745
            TabIndex        =   112
            Top             =   60
            Width           =   1005
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วย"
            Height          =   195
            Left            =   8310
            TabIndex        =   111
            Top             =   420
            Width           =   465
         End
      End
      Begin GridEX20.GridEX grdDataE 
         Height          =   2025
         Left            =   60
         TabIndex        =   118
         Top             =   240
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   3572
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
         FormatStyle(1)  =   "frmEMSSB25.frx":0708
         FormatStyle(2)  =   "frmEMSSB25.frx":0864
         FormatStyle(3)  =   "frmEMSSB25.frx":0914
         FormatStyle(4)  =   "frmEMSSB25.frx":09C8
         FormatStyle(5)  =   "frmEMSSB25.frx":0AA0
         FormatStyle(6)  =   "frmEMSSB25.frx":0B58
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB25.frx":0C38
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   13
      Top             =   -90
      Width           =   11655
      Begin VB.Frame fraAuth 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   54
         Top             =   1080
         Width           =   11415
         Begin EMS.ComboSelect cboAuthName 
            Height          =   315
            Left            =   1350
            TabIndex        =   5
            Top             =   915
            Width           =   3285
            _ExtentX        =   5794
            _ExtentY        =   556
            LockLevel       =   0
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
         Begin VB.CommandButton cmdSupplier 
            Caption         =   "..."
            Height          =   315
            Left            =   2040
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   200
            Width           =   375
         End
         Begin EMS.SmartTextBox txtSupplierCode 
            Height          =   315
            Left            =   1350
            TabIndex        =   2
            Top             =   195
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   5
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
         Begin EMS.SmartTextBox txtSupplierAddr 
            Height          =   315
            Left            =   1350
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   555
            Width           =   7500
            _ExtentX        =   13229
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
         Begin EMS.SmartTextBox txtAuthPos 
            Height          =   315
            Left            =   5550
            TabIndex        =   6
            Top             =   915
            Width           =   3300
            _ExtentX        =   5821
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
         Begin EMS.SmartTextBox txtSupplierName 
            Height          =   315
            Left            =   2430
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   195
            Width           =   6420
            _ExtentX        =   11324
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
         Begin EMS.SmartTextBox txtRefDesc 
            Height          =   315
            Left            =   1350
            TabIndex        =   156
            Top             =   915
            Width           =   7500
            _ExtentX        =   13229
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
         Begin VB.Label lblRefDesc 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงเอกสาร"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   300
            TabIndex        =   157
            Top             =   920
            Width           =   1005
         End
         Begin VB.Label lblAuthPos 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4890
            TabIndex        =   58
            Top             =   915
            Width           =   885
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   975
            TabIndex        =   57
            Top             =   555
            Width           =   315
         End
         Begin VB.Label lblSupplier 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1035
            TabIndex        =   56
            Top             =   195
            Width           =   255
         End
         Begin VB.Label lblAuthName 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กรมทางหลวงโดย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   105
            TabIndex        =   55
            Top             =   915
            Width           =   1200
         End
      End
      Begin VB.Frame fraP 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายการสั่งซื้อ"
         Height          =   3855
         Left            =   120
         TabIndex        =   36
         Top             =   2430
         Width           =   11415
         Begin GridEX20.GridEX grdDataP 
            Height          =   2025
            Left            =   60
            TabIndex        =   21
            Top             =   240
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   3572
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
            FormatStyle(1)  =   "frmEMSSB25.frx":0E10
            FormatStyle(2)  =   "frmEMSSB25.frx":0F6C
            FormatStyle(3)  =   "frmEMSSB25.frx":101C
            FormatStyle(4)  =   "frmEMSSB25.frx":10D0
            FormatStyle(5)  =   "frmEMSSB25.frx":11A8
            FormatStyle(6)  =   "frmEMSSB25.frx":1260
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB25.frx":1340
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Height          =   1545
            Left            =   30
            TabIndex        =   48
            Top             =   2280
            Width           =   11325
            Begin EMS.SmartTextBox txtAssetEqCode 
               Height          =   315
               Left            =   1605
               TabIndex        =   95
               TabStop         =   0   'False
               Top             =   780
               Width           =   735
               _ExtentX        =   1296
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
            Begin EMS.SmartTextBox txtAssetEqName 
               Height          =   315
               Left            =   2355
               TabIndex        =   94
               TabStop         =   0   'False
               Top             =   780
               Width           =   3045
               _ExtentX        =   5371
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
            Begin EMS.SmartTextBox txtUnitNameP 
               Height          =   315
               Left            =   8835
               TabIndex        =   92
               TabStop         =   0   'False
               Top             =   420
               Width           =   990
               _ExtentX        =   1746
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
            Begin VB.CommandButton cmdEditDetailP 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   9855
               TabIndex        =   24
               Top             =   780
               Width           =   1440
            End
            Begin EMS.SmartTextBox txtQuantityP 
               Height          =   315
               Left            =   6810
               TabIndex        =   22
               TabStop         =   0   'False
               Top             =   420
               Width           =   1500
               _ExtentX        =   2646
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
            Begin EMS.SmartTextBox txtPriceP 
               Height          =   315
               Left            =   6810
               TabIndex        =   23
               Top             =   780
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   16777215
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   9999999999999.99
               MaxLength       =   17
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
            Begin EMS.SmartTextBox txtTotPriceP 
               Height          =   315
               Left            =   8325
               TabIndex        =   49
               TabStop         =   0   'False
               Top             =   780
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               MaxValue        =   999999999.99
               MaxLength       =   14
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
            Begin EMS.SmartTextBox txtOffEqTypeCode 
               Height          =   315
               Left            =   1605
               TabIndex        =   77
               TabStop         =   0   'False
               Top             =   420
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               LockedBorderColor=   0
               DisableForeColor=   0
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   5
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
            Begin EMS.SmartTextBox txtOffEqTypeName 
               Height          =   315
               Left            =   2355
               TabIndex        =   78
               TabStop         =   0   'False
               Top             =   420
               Width           =   3045
               _ExtentX        =   5371
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               LockedBorderColor=   0
               DisableForeColor=   0
               Locked          =   -1  'True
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
            Begin EMS.SmartTextBox txtTotAmtNoVatP 
               Height          =   315
               Left            =   9825
               TabIndex        =   75
               TabStop         =   0   'False
               Top             =   60
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtOrderDetailP 
               Height          =   315
               Left            =   1605
               TabIndex        =   80
               TabStop         =   0   'False
               Top             =   60
               Width           =   3795
               _ExtentX        =   6694
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               LockedBorderColor=   0
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox txtTotAmtP 
               Height          =   315
               Left            =   6810
               TabIndex        =   84
               TabStop         =   0   'False
               Top             =   60
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtCountryP 
               Height          =   315
               Left            =   6810
               TabIndex        =   121
               Top             =   1140
               Width           =   1500
               _ExtentX        =   2646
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
            Begin EMS.SmartTextBox txtOffEqProperty 
               Height          =   315
               Left            =   1605
               TabIndex        =   123
               Top             =   1140
               Width           =   1300
               _ExtentX        =   2302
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
            Begin EMS.SmartTextBox txtOffEqModel 
               Height          =   315
               Left            =   4110
               TabIndex        =   124
               Top             =   1140
               Width           =   1305
               _ExtentX        =   2302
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
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ยี่ห้อ/รุ่นแบบ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3120
               TabIndex        =   126
               Top             =   1140
               Width           =   915
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลักษณะ/คุณสมบัติ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   270
               TabIndex        =   125
               Top             =   1140
               Width           =   1245
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเทศที่ผลิต"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5760
               TabIndex        =   122
               Top             =   1140
               Width           =   975
            End
            Begin VB.Label lblAsset 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสครุภัณฑ์สำนักงาน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   30
               TabIndex        =   96
               Top             =   780
               Width           =   1500
            End
            Begin VB.Label Label35 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วย"
               Height          =   195
               Left            =   8310
               TabIndex        =   91
               Top             =   420
               Width           =   465
            End
            Begin VB.Label Label31 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาสินค้า"
               Height          =   195
               Left            =   5745
               TabIndex        =   85
               Top             =   60
               Width           =   1005
            End
            Begin VB.Label Label22 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมราคาจริง"
               Height          =   195
               Left            =   8730
               TabIndex        =   76
               Top             =   60
               Width           =   1005
            End
            Begin VB.Label lblEq 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทครุภัณฑ์"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   135
               TabIndex        =   79
               Top             =   420
               Width           =   1395
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รายการสิ่งของ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   480
               TabIndex        =   52
               Top             =   60
               Width           =   1050
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   6195
               TabIndex        =   51
               Top             =   420
               Width           =   555
            End
            Begin VB.Label lblPriceP 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาจริง หน่วยละ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   5295
               TabIndex        =   50
               Top             =   780
               Width           =   1455
            End
         End
      End
      Begin VB.CommandButton cmdF101 
         Caption         =   "..."
         Height          =   315
         Left            =   9060
         TabIndex        =   93
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdF128 
         Caption         =   "..."
         Height          =   315
         Left            =   3900
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdF128Date 
         Height          =   300
         Left            =   5940
         Style           =   1  'Graphical
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF128 
         Height          =   315
         Left            =   1680
         TabIndex        =   0
         Top             =   240
         Width           =   2200
         _ExtentX        =   3889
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
      Begin EMS.SmartTextBox txtUpdateDatetime 
         Height          =   315
         Left            =   9675
         TabIndex        =   37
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
         Locked          =   -1  'True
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
         Left            =   6390
         TabIndex        =   38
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
         Locked          =   -1  'True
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
         Left            =   3660
         TabIndex        =   39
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
         Locked          =   -1  'True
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
         Left            =   645
         TabIndex        =   40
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
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   7050
         TabIndex        =   12
         Top             =   240
         Width           =   2000
         _ExtentX        =   3519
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
      Begin MSMask.MaskEdBox mskF128 
         Height          =   300
         Left            =   4950
         TabIndex        =   1
         Top             =   240
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtVat 
         Height          =   315
         Left            =   8685
         TabIndex        =   81
         TabStop         =   0   'False
         Top             =   600
         Width           =   450
         _ExtentX        =   794
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtVatType 
         Height          =   315
         Left            =   7050
         TabIndex        =   86
         TabStop         =   0   'False
         Top             =   600
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS_Control.SmartTab tabMenu 
         Height          =   375
         Left            =   120
         TabIndex        =   53
         Top             =   690
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   661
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
      Begin VB.Frame fraCon 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   59
         Top             =   1080
         Width           =   11415
         Begin VB.CommandButton cmdConsignDateTo 
            Height          =   300
            Left            =   4080
            Style           =   1  'Graphical
            TabIndex        =   164
            TabStop         =   0   'False
            Top             =   930
            Width           =   375
         End
         Begin VB.CommandButton cmdConsignDateFr 
            Height          =   300
            Left            =   2340
            Style           =   1  'Graphical
            TabIndex        =   163
            TabStop         =   0   'False
            Top             =   930
            Width           =   375
         End
         Begin VB.CheckBox chkPayType 
            BackColor       =   &H80000001&
            Caption         =   "จ่ายเป็นงวด"
            Height          =   195
            Left            =   8490
            TabIndex        =   158
            Top             =   200
            Width           =   1500
         End
         Begin EMS.SmartTextBox txtFinePercentB 
            Height          =   315
            Left            =   6660
            TabIndex        =   98
            Top             =   555
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.ComboSelect cboConPeriod 
            Height          =   315
            Left            =   1950
            TabIndex        =   97
            Top             =   570
            Width           =   1850
            _ExtentX        =   3254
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
         Begin EMS.SmartTextBox txtConLocation 
            Height          =   315
            Left            =   1320
            TabIndex        =   7
            Top             =   195
            Width           =   6130
            _ExtentX        =   10821
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtConPeriod 
            Height          =   315
            Left            =   1320
            TabIndex        =   8
            Top             =   570
            Width           =   585
            _ExtentX        =   1032
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999
            MaxLength       =   3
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
         Begin EMS.SmartTextBox txtFinePercentS 
            Height          =   315
            Left            =   6660
            TabIndex        =   9
            Top             =   915
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   21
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
         Begin EMS.SmartTextBox txtFinePercentNS 
            Height          =   315
            Left            =   8520
            TabIndex        =   127
            Top             =   915
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   21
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
         Begin MSMask.MaskEdBox mskConsignDateFr 
            Height          =   300
            Left            =   1320
            TabIndex        =   159
            Top             =   945
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskConsignDateTo 
            Height          =   300
            Left            =   3060
            TabIndex        =   160
            Top             =   945
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblConsignDateTo 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   2820
            TabIndex        =   162
            Top             =   945
            Width           =   255
         End
         Begin VB.Label lblConsignDateFr 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ส่งมอบจาก"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   150
            TabIndex        =   161
            Top             =   945
            Width           =   1155
         End
         Begin VB.Label lblFinePercentS_2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ของค่างาน  /"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   7470
            TabIndex        =   73
            Top             =   915
            Width           =   945
         End
         Begin VB.Label lblFinePercent 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อัตราค่าปรับ การซื้อ ในอัตราร้อยละ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   3840
            TabIndex        =   64
            Top             =   555
            Width           =   2745
         End
         Begin VB.Label lblFinePercentS 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "การจ้าง ในอัตราร้อยละ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   3840
            TabIndex        =   63
            Top             =   915
            Width           =   2745
         End
         Begin VB.Label lblFinePercentNS 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ของค่างานที่ยังไม่ได้รับมอบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   9420
            TabIndex        =   62
            Top             =   915
            Width           =   2115
         End
         Begin VB.Label lblConPeriod 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ระยะเวลาส่งมอบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   90
            TabIndex        =   61
            Top             =   570
            Width           =   1155
         End
         Begin VB.Label lblConLocation 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานที่ส่งมอบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   270
            TabIndex        =   60
            Top             =   195
            Width           =   975
         End
      End
      Begin VB.Frame fraDesc 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   65
         Top             =   1080
         Width           =   11415
         Begin EMS.SmartTextBox txtDESC1 
            Height          =   315
            Left            =   525
            TabIndex        =   10
            Top             =   195
            Width           =   4620
            _ExtentX        =   8149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtDESC2 
            Height          =   315
            Left            =   525
            TabIndex        =   11
            Top             =   555
            Width           =   4620
            _ExtentX        =   8149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            Height          =   255
            Left            =   240
            TabIndex        =   67
            Top             =   555
            Width           =   195
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            Height          =   255
            Left            =   240
            TabIndex        =   66
            Top             =   195
            Width           =   195
         End
      End
      Begin VB.Frame fraRemark 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   68
         Top             =   1080
         Width           =   11415
         Begin EMS.SmartTextBox txtRemark1 
            Height          =   315
            Left            =   525
            TabIndex        =   14
            Top             =   195
            Width           =   4620
            _ExtentX        =   8149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtRemark2 
            Height          =   315
            Left            =   525
            TabIndex        =   15
            Top             =   560
            Width           =   4620
            _ExtentX        =   8149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtRemark3 
            Height          =   315
            Left            =   525
            TabIndex        =   16
            Top             =   915
            Width           =   4620
            _ExtentX        =   8149
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtRemark4 
            Height          =   315
            Left            =   5460
            TabIndex        =   17
            Top             =   195
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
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
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            Height          =   255
            Left            =   300
            TabIndex        =   72
            Top             =   195
            Width           =   135
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            Height          =   255
            Left            =   300
            TabIndex        =   71
            Top             =   560
            Width           =   135
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            Height          =   255
            Left            =   300
            TabIndex        =   70
            Top             =   915
            Width           =   135
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            Height          =   255
            Left            =   5235
            TabIndex        =   69
            Top             =   195
            Width           =   135
         End
      End
      Begin VB.Frame fraGFMIS 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   87
         Top             =   1080
         Width           =   11415
         Begin EMS.SmartTextBox txtGFMISAccName 
            Height          =   315
            Left            =   1290
            TabIndex        =   19
            Top             =   560
            Width           =   6480
            _ExtentX        =   11430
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
         Begin EMS.SmartTextBox txtGFMISBankName 
            Height          =   315
            Left            =   1290
            TabIndex        =   20
            Top             =   920
            Width           =   6480
            _ExtentX        =   11430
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
         Begin EMS.SmartTextBox txtGFMISAccNo 
            Height          =   315
            Left            =   1290
            TabIndex        =   18
            Top             =   200
            Width           =   2880
            _ExtentX        =   5080
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขบัญชี"
            Height          =   255
            Left            =   180
            TabIndex        =   90
            Top             =   200
            Width           =   1065
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อธนาคาร"
            Height          =   255
            Left            =   450
            TabIndex        =   89
            Top             =   920
            Width           =   795
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อบัญชี"
            Height          =   255
            Left            =   675
            TabIndex        =   88
            Top             =   560
            Width           =   570
         End
      End
      Begin EMS.SmartTextBox txtF101Date 
         Height          =   315
         Left            =   10320
         TabIndex        =   136
         TabStop         =   0   'False
         Top             =   240
         Width           =   1000
         _ExtentX        =   1773
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
         BackStyle       =   0  'Transparent
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   10050
         TabIndex        =   138
         Top             =   600
         Width           =   1545
      End
      Begin VB.Label lblF101Date 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         Height          =   195
         Left            =   9750
         TabIndex        =   137
         Top             =   210
         Width           =   495
      End
      Begin VB.Label Label30 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9045
         TabIndex        =   83
         Top             =   600
         Width           =   255
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ภาษี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6645
         TabIndex        =   82
         Top             =   600
         Width           =   345
      End
      Begin VB.Label lblF101 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6540
         TabIndex        =   45
         Top             =   240
         Width           =   435
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   120
         TabIndex        =   44
         Top             =   6360
         Width           =   855
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2940
         TabIndex        =   43
         Top             =   6360
         Width           =   1095
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8730
         TabIndex        =   42
         Top             =   6360
         Width           =   1095
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5595
         TabIndex        =   41
         Top             =   6360
         Width           =   855
      End
      Begin VB.Label lblF128Date 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4560
         TabIndex        =   35
         Top             =   240
         Width           =   315
      End
      Begin VB.Label lblF128 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบสั่งซื้อ / สั่งจ้างเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   30
         TabIndex        =   33
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.CommandButton cmdGFMIS 
      Caption         =   "พิมพ์แนบGFMIS"
      Height          =   375
      Left            =   6930
      TabIndex        =   30
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5535
      TabIndex        =   29
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4170
      TabIndex        =   28
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   31
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   27
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   26
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   25
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   32
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   47
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSB25"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB25"
Private Const FORM_TITLE = "การสั่งซื้อ / สั่งจ้าง (พ.1-28)"
Private Const SCREEN_ID = "EMSSB25"
Private mSCREEN_NO As String

Private Const doc_status As String = "สถานะ : "

Private Const DOC_STATUS_Y As String = "ตรวจรับแล้ว"
Private Const DOC_STATUS_N As String = "จัดทำ"

Private Const TAB_MAIN As String = "สั่งซื้อ/สั่งจ้าง"
Private Const TAB_AGREEMENT As String = "ข้อตกลง"
Private Const TAB_DETAIL As String = "รายละเอียด"
Private Const TAB_REMARK As String = "หมายเหตุ"
Private Const TAB_GFMIS As String = "GFMIS"

Private Const FRAME_S_HIGH As Double = 1790
Private Const NEW_TEXTBOX_S_TOP As String = 1280

Private f128_service As clsF128_DAO
Private f128_data As clsF128_DTO

Private FormMode As Enum_ScrMode

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mConPeriodLeft As Double

Private blnVisFrame() As Boolean

Private Enum TABFORM
   MAIN_TAB = 0
   AGREEMENT
   DETAILS
   REMARKS
   GFMIS
   COUNT_TAB
End Enum

Private Enum GRID_DATA
   COL_F128_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL_GRID
   COL_PRICE
   COL_TOTAL_PRICE
   COL_COUNT
End Enum

Private Enum GRID_DATA_E
   COL_F128_D_ID = GRID_DATA.COL_COUNT
   COL_F101_D_ID
   COL_UNIT_ID
   COL_ORDER_DETAIL
   COL_PC_COUNTRY
   COL_EQ_TYPE_CODE
   COL_EQ_TYPE_NAME
   COL_EQ_MAKE_CODE
   COL_EQ_MAKE_NAME
   COL_EQ_MODEL_CODE
   COL_EQ_MODEL_NAME
   COL_COUNT
End Enum

Private Enum GRID_DATA_P
   COL_F128_P_ID = GRID_DATA.COL_COUNT
   COL_F101_P_ID
   COL_UNIT_ID
   COL_ORDER_DETAIL
   COL_PC_COUNTRY
   COL_OFF_EQ_TYPE_CODE
   COL_OFF_EQ_TYPE_NAME
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_OFF_EQ_PROPERTY
   COL_OFF_EQ_MODEL
   COL_COUNT
End Enum

Private Enum GRID_DATA_S
   COL_F128_S_ID = GRID_DATA.COL_COUNT
   COL_F101_S_ID
   COL_OFF_EQ_ID
   COL_SERVICE_DESC
   COL_SERVICE_DESC_INS
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   F101
   F101_ARRAY
   CONSIGN
   SUPPLIER
   EQUIP
   GRID_SELECT
End Enum

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   Call SetServiceCode
   
   Call InitForm_Style(Me, True, True)
   
   Set f128_service = New clsF128_DAO
   Set f128_data = New clsF128_DTO
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   ReDim blnVisFrame(TABFORM.COUNT_TAB) As Boolean
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         Call InitGridE
         
      Case gAppType.App_Part_Type_P
         Call InitGridP
         
      Case gAppType.App_Part_Type_S
         Call initGridS
   End Select
   
   Call LoadControl
   Call SetFrameSelect(MAIN_TAB)
   
   FormMode = initial
   Call SetFormMode(FormMode)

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
   Set mCGridEx = Nothing
   Set mCArray = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGridE()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdDataE, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 35, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 20, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา(รวม)", 20, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
                                       
   m_TotalWidth = 100
   
   Call CrateGrid(grdDataE, m_GXColumns, m_TotalWidth, 310)
   Call mCArray.init(GRID_DATA_E.COL_COUNT)
   Call mCGridEx.InitObject(grdDataE, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridE")
   Err.Raise gErrhandler.LastErrNo, "InitGridE", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridP()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdDataP, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 35, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 20, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา(รวม)", 20, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
                                       
   m_TotalWidth = 100
   
   Call CrateGrid(grdDataP, m_GXColumns, m_TotalWidth, 310)
   Call mCArray.init(GRID_DATA_P.COL_COUNT)
   Call mCGridEx.InitObject(grdDataP, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridP")
   Err.Raise gErrhandler.LastErrNo, "InitGridP", gErrhandler.LastErrMsg
End Sub

Private Sub initGridS()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdDataS, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 35, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 20, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา(รวม)", 20, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
                  
   m_TotalWidth = 100
   
   Call CrateGrid(grdDataS, m_GXColumns, m_TotalWidth, 310)
   Call mCArray.init(GRID_DATA_S.COL_COUNT)
   Call mCGridEx.InitObject(grdDataS, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridS")
   Err.Raise gErrhandler.LastErrNo, "InitGridS", gErrhandler.LastErrMsg
End Sub

Private Sub SetServiceCode()
On Error GoTo ErrHandle

   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   cmdPrint.tag = SERVICE_CODE_PRINT
   cmdGFMIS.tag = "PRINT_GFMIS"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetServicCode")
   Err.Raise gErrhandler.LastErrNo, "SetServicCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableServiceCode()
On Error GoTo ErrHandle
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   cmdAdd.Enabled = IIf(cmdAdd.Enabled, cBoolTag(cmdAdd.tag), False)
   cmdEdit.Enabled = IIf(cmdEdit.Enabled, cBoolTag(cmdEdit.tag), False)
   cmdDelete.Enabled = IIf(cmdDelete.Enabled, cBoolTag(cmdDelete.tag), False)
   cmdSearch.Enabled = IIf(cmdSearch.Enabled, cBoolTag(cmdSearch.tag), False)
   cmdPrint.Enabled = IIf(cmdPrint.Enabled, cBoolTag(cmdPrint.tag), False)
   cmdGFMIS.Enabled = IIf(cmdGFMIS.Enabled, cBoolTag(cmdGFMIS.tag), False)
   
   cmdF128.Enabled = IIf(cmdF128.Enabled, cBoolTag(cmdSearch.tag), False)
   
   If Not mLock Is Nothing Then mLock.LockUI
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetEnableServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetEnableServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim tabIndex As Integer
   Dim blnPartTypeS As Boolean
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then blnPartTypeS = True
   
   Call SetTabIndex(txtF128, tabIndex)
   Call SetTabIndex(cmdF128, tabIndex)
   Call SetTabIndex(mskF128, tabIndex)
   Call SetTabIndex(cmdF128Date, tabIndex)
   Call SetTabIndex(txtF101No, tabIndex)
   Call SetTabIndex(cmdF101, tabIndex)
   
   Call SetTabIndex(txtSupplierCode, tabIndex)
   Call SetTabIndex(cmdSupplier, tabIndex)
   Call SetTabIndex(cboAuthName, tabIndex)
   Call SetTabIndex(txtAuthPos, tabIndex)
   
   Call SetTabIndex(txtConLocation, tabIndex)
   Call SetTabIndex(chkPayType, tabIndex)
   Call SetTabIndex(txtConPeriod, tabIndex)
   Call SetTabIndex(cboConPeriod, tabIndex)
   
   If blnPartTypeS Then
      Call SetTabIndex(mskConsignDateFr, tabIndex)
      Call SetTabIndex(cmdConsignDateFr, tabIndex)
      Call SetTabIndex(mskConsignDateTo, tabIndex)
      Call SetTabIndex(cmdConsignDateTo, tabIndex)
   End If
   
   Call SetTabIndex(txtFinePercentB, tabIndex)
   Call SetTabIndex(txtFinePercentS, tabIndex)
   Call SetTabIndex(txtFinePercentNS, tabIndex)
   
   Call SetTabIndex(txtRemark1, tabIndex)
   Call SetTabIndex(txtRemark2, tabIndex)
   Call SetTabIndex(txtRemark3, tabIndex)
   Call SetTabIndex(txtRemark4, tabIndex)
   
   Call SetTabIndex(txtDESC1, tabIndex)
   Call SetTabIndex(txtDESC2, tabIndex)
   
   Call SetTabIndex(txtGFMISAccNo, tabIndex)
   Call SetTabIndex(txtGFMISAccName, tabIndex)
   Call SetTabIndex(txtGFMISBankName, tabIndex)
   
   Call SetTabIndex(cmdAdd, tabIndex)
   Call SetTabIndex(cmdEdit, tabIndex)
   Call SetTabIndex(cmdDelete, tabIndex)
   Call SetTabIndex(cmdSearch, tabIndex)
   Call SetTabIndex(cmdPrint, tabIndex)
   
   Call SetTabIndex(cmdSave, tabIndex)
   Call SetTabIndex(cmdCancel, tabIndex)
   Call SetTabIndex(cmdExit, tabIndex)
   
   Call SetTextBoxProperty(txtF128, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF101No, 20, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtSupplierCode, 4, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtAuthPos, 100, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtConLocation, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtConPeriod, 3, eNumberOnly, vbRightJustify, "999")
   Call SetTextBoxProperty(txtFinePercentB, 5, eCurrency, vbRightJustify, "100.00")
   Call SetTextBoxProperty(txtFinePercentS, 5, eCurrency, vbRightJustify, "100.00")
   Call SetTextBoxProperty(txtFinePercentNS, 5, eCurrency, vbRightJustify, "100.00")
   
   Call SetTextBoxProperty(txtRemark1, 50, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtRemark2, 50, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtRemark3, 50, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtRemark4, 50, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtDESC1, 50, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtDESC2, 50, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtGFMISAccNo, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtGFMISAccName, 250, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtGFMISBankName, 250, eNormal, vbLeftJustify)
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         fraP.Visible = False
         fraS.Visible = False
         
         lblFinePercentS.ForeColor = CONST_TEXT_BLACK
         lblFinePercentS_2.ForeColor = CONST_TEXT_BLACK
         lblFinePercentNS.ForeColor = CONST_TEXT_BLACK
         
         Call SetTabIndex(grdDataE, tabIndex)
         Call SetTabIndex(txtEqMakeCode, tabIndex)
         Call SetTabIndex(cmdEqMakeCode, tabIndex)
         Call SetTabIndex(txtEqModelCode, tabIndex)
         Call SetTabIndex(cmdEqModelCode, tabIndex)
         Call SetTabIndex(txtPriceE, tabIndex)
         Call SetTabIndex(txtCountryE, tabIndex)
         Call SetTabIndex(cmdEditDetailE, tabIndex)
         
         Call SetTextBoxProperty(txtEqMakeCode, 3, eNumberOnly, vbLeftJustify, "999")
         Call SetTextBoxProperty(txtEqModelCode, 3, eNumberOnly, vbLeftJustify, "999")
         Call SetTextBoxProperty(txtPriceE, 20, eCurrency, vbRightJustify)
         Call SetTextBoxProperty(txtCountryE, 20, eNormal, vbLeftJustify)
         
      Case gAppType.App_Part_Type_P
         fraE.Visible = False
         fraS.Visible = False
         
         lblFinePercentS.ForeColor = CONST_TEXT_BLACK
         lblFinePercentS_2.ForeColor = CONST_TEXT_BLACK
         lblFinePercentNS.ForeColor = CONST_TEXT_BLACK
         
         Call SetTabIndex(grdDataP, tabIndex)
         Call SetTabIndex(txtPriceP, tabIndex)
         Call SetTabIndex(txtOffEqProperty, tabIndex)
         Call SetTabIndex(txtOffEqModel, tabIndex)
         Call SetTabIndex(txtCountryE, tabIndex)
         Call SetTabIndex(cmdEditDetailE, tabIndex)
         
         Call SetTextBoxProperty(txtPriceP, 20, eCurrency, vbRightJustify)
         Call SetTextBoxProperty(txtOffEqProperty, 100, eNormal, vbLeftJustify)
         Call SetTextBoxProperty(txtOffEqModel, 100, eNormal, vbLeftJustify)
         Call SetTextBoxProperty(txtCountryP, 20, eNormal, vbLeftJustify)
         
      Case gAppType.App_Part_Type_S
         fraE.Visible = False
         fraP.Visible = False
         
         lblFinePercent.ForeColor = CONST_TEXT_BLACK
         
         Call SetTabIndex(grdDataS, tabIndex)
         Call SetTabIndex(txtPriceS, tabIndex)
         Call SetTabIndex(cmdEditDetailS, tabIndex)
         
         Call SetTextBoxProperty(txtPriceS, 20, eCurrency, vbRightJustify)
   End Select
   
   tabMenu.FixWidth = False
   
   Call tabMenu.AddMenu(TAB_MAIN)
   Call tabMenu.AddMenu(TAB_AGREEMENT)
   Call tabMenu.AddMenu(TAB_DETAIL)
   Call tabMenu.AddMenu(TAB_REMARK)
   Call tabMenu.AddMenu(TAB_GFMIS)
   Call tabMenu.ShowMenu
   
   Call cboConPeriod.AddItemData(gExpectDate.WorkingName, , gExpectDate.Working)
   Call cboConPeriod.AddItemData(gExpectDate.NonWorkingName, , gExpectDate.NonWorking)
   
   mskF128 = gConstMskDate
   cmdF128Date.Picture = LoadResPicture("CALENDAR", 0)
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   
   cboAuthName.Clone = gCboOfficer
   cboAuthName.LockLevel = cbsOffice
   cboAuthName.roleName = lblAuthName.Caption
   
   fraAuth.BackColor = COLOR_TAB_PANEL
   fraCon.BackColor = COLOR_TAB_PANEL
   fraDesc.BackColor = COLOR_TAB_PANEL
   fraRemark.BackColor = COLOR_TAB_PANEL
   fraGFMIS.BackColor = COLOR_TAB_PANEL
   chkPayType.BackColor = COLOR_TAB_PANEL
   
   chkPayType.Visible = blnPartTypeS
   
   txtFinePercentB.Enabled = Not blnPartTypeS
   txtFinePercentS.Enabled = blnPartTypeS
   txtFinePercentNS.Enabled = blnPartTypeS
   
   lblRefDesc.Visible = blnPartTypeS
   txtRefDesc.Visible = blnPartTypeS
   
   lblConsignDateFr.Visible = blnPartTypeS
   mskConsignDateFr.Visible = blnPartTypeS
   cmdConsignDateFr.Visible = blnPartTypeS

   lblConsignDateTo.Visible = blnPartTypeS
   mskConsignDateTo.Visible = blnPartTypeS
   cmdConsignDateTo.Visible = blnPartTypeS
   
   If blnPartTypeS Then
      Call cboConPeriod.AddItemData(gExpectDate.DateName, , gExpectDate.Date)
      
      mskConsignDateFr = gConstMskDate
      mskConsignDateTo = gConstMskDate
      cmdConsignDateFr.Picture = LoadResPicture("CALENDAR", 0)
      cmdConsignDateTo.Picture = LoadResPicture("CALENDAR", 0)
      
      fraAuth.Height = FRAME_S_HIGH
      fraCon.Height = FRAME_S_HIGH
      fraDesc.Height = FRAME_S_HIGH
      fraRemark.Height = FRAME_S_HIGH
      fraGFMIS.Height = FRAME_S_HIGH
      
      lblAuthName.Top = NEW_TEXTBOX_S_TOP
      cboAuthName.Top = NEW_TEXTBOX_S_TOP
      txtAuthPos.Top = NEW_TEXTBOX_S_TOP
      
      mConPeriodLeft = cboConPeriod.Left
   End If
   
   mCArray.Clear
   mCGridEx.Rebind
   
   Call SetCboConPeriod
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetFrameSelect(ByVal selectIndex As TABFORM)
On Error GoTo ErrHandle
    
    Dim i As Integer
    Dim Index As Integer
    For i = 0 To TABFORM.COUNT_TAB - 1
         blnVisFrame(i) = False
    Next
    blnVisFrame(selectIndex) = True
    Index = selectIndex
    
    fraAuth.Visible = blnVisFrame(TABFORM.MAIN_TAB)
    fraCon.Visible = blnVisFrame(TABFORM.AGREEMENT)
    fraDesc.Visible = blnVisFrame(TABFORM.DETAILS)
    fraRemark.Visible = blnVisFrame(TABFORM.REMARKS)
    fraGFMIS.Visible = blnVisFrame(TABFORM.GFMIS)
    
    tabMenu.Selected(Index) = True
    
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetFrameSelect")
    Err.Raise gErrhandler.LastErrNo, "SetFrameSelect", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnHaveData As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True
      
      Case Enum_ScrMode.Add
         blnAdd = True
      
      Case Enum_ScrMode.edit
         blnEdit = True
      
      Case Enum_ScrMode.Ready
         blnReady = True
   End Select

   If mCArray.ItemCount > 0 Then blnHaveData = True
   
   txtF128.Locked = False
   cmdF128.Enabled = blnInit Or blnReady
   mskF128.Enabled = blnAdd Or blnEdit
   cmdF128Date.Enabled = blnAdd Or blnEdit
   txtF101No.Locked = Not blnAdd
   cmdF101.Enabled = blnAdd
   
   txtSupplierCode.Locked = blnInit Or blnReady
   cmdSupplier.Enabled = blnAdd Or blnEdit
   cboAuthName.Enabled = blnAdd Or blnEdit
   txtAuthPos.Locked = blnInit Or blnReady
   
   txtConLocation.Locked = blnInit Or blnReady
   chkPayType.Enabled = blnAdd Or blnEdit
   txtConPeriod.Locked = blnInit Or blnReady
   cboConPeriod.Enabled = blnAdd Or blnEdit
   mskConsignDateFr.Enabled = blnAdd Or blnEdit
   mskConsignDateTo.Enabled = blnAdd Or blnEdit
   cmdConsignDateFr.Enabled = blnAdd Or blnEdit
   cmdConsignDateTo.Enabled = blnAdd Or blnEdit
   txtFinePercentB.Locked = blnInit Or blnReady
   txtFinePercentS.Locked = blnInit Or blnReady
   txtFinePercentNS.Locked = blnInit Or blnReady
   
   txtDESC1.Locked = blnInit Or blnReady
   txtDESC2.Locked = blnInit Or blnReady
   
   txtRemark1.Locked = blnInit Or blnReady
   txtRemark2.Locked = blnInit Or blnReady
   txtRemark3.Locked = blnInit Or blnReady
   txtRemark4.Locked = blnInit Or blnReady
   
   txtGFMISAccNo.Locked = blnInit Or blnReady
   txtGFMISAccName.Locked = blnInit Or blnReady
   txtGFMISBankName.Locked = blnInit Or blnReady

   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         grdDataE.Enabled = Not blnInit And blnHaveData
         txtEqMakeCode.Locked = blnInit Or blnReady Or Not blnHaveData
         cmdEqMakeCode.Enabled = (blnAdd Or blnEdit) And blnHaveData
         txtEqModelCode.Locked = blnInit Or blnReady Or Not blnHaveData
         cmdEqModelCode.Enabled = (blnAdd Or blnEdit) And blnHaveData
         txtPriceE.Locked = blnInit Or blnReady Or Not blnHaveData
         txtCountryE.Locked = blnInit Or blnReady Or Not blnHaveData
         cmdEditDetailE.Enabled = (blnAdd Or blnEdit) And blnHaveData
      
      Case gAppType.App_Part_Type_P
         grdDataP.Enabled = Not blnInit And blnHaveData
         txtPriceP.Locked = blnInit Or blnReady Or Not blnHaveData
         txtOffEqProperty.Locked = blnInit Or blnReady Or Not blnHaveData
         txtOffEqModel.Locked = blnInit Or blnReady Or Not blnHaveData
         txtCountryP.Locked = blnInit Or blnReady Or Not blnHaveData
         cmdEditDetailP.Enabled = (blnAdd Or blnEdit) And blnHaveData
      
      Case gAppType.App_Part_Type_S
         grdDataS.Enabled = Not blnInit And blnHaveData
         txtPriceS.Locked = blnInit Or blnReady Or Not blnHaveData
         cmdEditDetailS.Enabled = (blnAdd Or blnEdit) And blnHaveData
   End Select

   cmdAdd.Enabled = blnInit Or blnReady
   cmdEdit.Enabled = blnReady
   cmdDelete.Enabled = blnReady
   cmdSearch.Enabled = blnInit Or blnReady
   cmdPrint.Enabled = blnReady
   cmdGFMIS.Enabled = blnReady
   cmdSave.Enabled = blnAdd Or blnEdit
   cmdCancel.Enabled = blnAdd Or blnEdit
   cmdExit.Enabled = blnInit Or blnReady

   cmdAdd.Visible = Not blnEdit
   cmdEdit.Visible = blnEdit Or blnReady
   cmdDelete.Visible = blnReady
   cmdSearch.Visible = blnInit Or blnReady
   cmdPrint.Visible = blnReady
   cmdGFMIS.Visible = blnReady
   cmdSave.Visible = blnAdd Or blnEdit
   cmdCancel.Visible = blnAdd Or blnEdit
   cmdExit.Visible = blnInit Or blnReady
   
   Call SetDocStatus
   Call SetEnableServiceCode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub

Private Sub AfterGetData()
On Error GoTo ErrHandle
   
   Call SetUI
   
   FormMode = Ready
   Call SetFormMode(FormMode)
   Call SetFrameSelect(MAIN_TAB)
   Call CalculateTotal
   Call SetCboConPeriod

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "AfterGetData")
    Err.Raise gErrhandler.LastErrNo, "AfterGetData", gErrhandler.LastErrMsg
End Sub

Private Sub AfterGetRefData()
On Error GoTo ErrHandle
   
   Call SetUI(F101)
   Call SetUI(F101_ARRAY)
   Call SetUI(SUPPLIER)
   Call SetUI(GRID_SELECT)
   Call SetFormMode(FormMode)
   Call SetSupplierByF101
   Call CalculateTotal
   Call SetCboConPeriod
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "AfterGetRefData")
    Err.Raise gErrhandler.LastErrNo, "AfterGetRefData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal typeUI As TYPE_UI = TYPE_UI.ALL, Optional ByVal notClearF128No As Boolean = False)
On Error GoTo ErrHandle

   Dim i As Integer
   
   Select Case typeUI
      Case TYPE_UI.ALL
         f128_data.SET_F128_ID = ""
         f128_data.SET_DOC_STATUS = ""
         f128_data.SET_PAY_TYPE = ""
         
         If Not notClearF128No Then txtF128.Text = ""
         mskF128 = gConstMskDate
         lblStatus.Caption = ""
         
         txtSupplierCode.Text = ""
         txtSupplierName.Text = ""
         txtSupplierAddr.Text = ""
         cboAuthName.TextClear
         txtAuthPos.Text = ""
         
         txtConLocation.Text = ""
         chkPayType.value = Unchecked
         txtFinePercentB.Text = ""
         txtFinePercentS.Text = ""
         txtFinePercentNS.Text = ""
         
         txtDESC1.Text = ""
         txtDESC2.Text = ""
         
         txtRemark1.Text = ""
         txtRemark2.Text = ""
         txtRemark3.Text = ""
         txtRemark4.Text = ""
         
         txtGFMISAccNo.Text = ""
         txtGFMISAccName.Text = ""
         txtGFMISBankName.Text = ""

         txtCreateUser.Text = ""
         txtCreateDatetime.Text = ""
         txtUpdateUser.Text = ""
         txtUpdateDatetime.Text = ""

         mCArray.Clear
         mCGridEx.Rebind
         
         Call ClearUI(F101)
         Call ClearUI(GRID_SELECT)
         
      Case TYPE_UI.F101
         f128_data.SET_F101_ID = ""
         txtF101No.Text = ""
         txtF101Date.Text = ""
         txtVatType.Text = ""
         txtVat.Text = ""
         txtRefDesc.Text = ""
         Call ClearUI(CONSIGN)
      
      Case TYPE_UI.CONSIGN
         txtConPeriod.Text = ""
         cboConPeriod.TextClear
         mskConsignDateFr = gConstMskDate
         mskConsignDateTo = gConstMskDate
         Call SetCboConPeriod
         
      Case TYPE_UI.SUPPLIER
         f128_data.SET_SUPPLIER_ID = ""
         txtSupplierCode.Text = ""
         txtSupplierName.Text = ""
         txtSupplierAddr.Text = ""
         
      Case TYPE_UI.GRID_SELECT
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               txtOrderDetailE.Text = ""
               txtEqTypeCode.Text = ""
               txtEqTypeName.Text = ""
               txtEqMakeCode.Text = ""
               txtEqMakeName.Text = ""
               txtEqModelCode.Text = ""
               txtEqModelName.Text = ""
               txtTotAmtE.Text = ""
               txtTotAmtNoVatE.Text = ""
               txtQuantityE.Text = ""
               txtUnitNameE.Text = ""
               txtPriceE.Text = ""
               txtTotPriceE.Text = ""
               txtCountryE.Text = ""
            
            Case gAppType.App_Part_Type_P
               txtOrderDetailP.Text = ""
               txtOffEqTypeCode.Text = ""
               txtOffEqTypeName.Text = ""
               txtAssetEqCode.Text = ""
               txtAssetEqName.Text = ""
               txtOffEqProperty.Text = ""
               txtOffEqModel.Text = ""
               txtTotAmtP.Text = ""
               txtTotAmtNoVatP.Text = ""
               txtQuantityP.Text = ""
               txtUnitNameP.Text = ""
               txtPriceP.Text = ""
               txtTotPriceP.Text = ""
               txtCountryP.Text = ""
            
            Case gAppType.App_Part_Type_S
               txtOrderDetailS.Text = ""
               txtTotAmtS.Text = ""
               txtTotAmtNoVatS.Text = ""
               txtQuantityS.Text = ""
               txtUnitNameS.Text = ""
               txtPriceS.Text = ""
               txtTotPriceS.Text = ""
         End Select
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim pdata() As String
   Dim blnParyTypeS As Boolean
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         ReDim pdata(GRID_DATA_E.COL_COUNT) As String
      
      Case gAppType.App_Part_Type_P
         ReDim pdata(GRID_DATA_P.COL_COUNT) As String
         
      Case gAppType.App_Part_Type_S
         ReDim pdata(GRID_DATA_S.COL_COUNT) As String
         blnParyTypeS = True
   End Select
   
   For i = 1 To mCArray.ItemCount
   
      pdata(GRID_DATA.COL_F128_ORDER_NO) = pdata(GRID_DATA.COL_F128_ORDER_NO) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_F128_ORDER_NO), 0) & "|"
      
      pdata(GRID_DATA.COL_QUANTITY) = pdata(GRID_DATA.COL_QUANTITY) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY), 0) & "|"
      
      pdata(GRID_DATA.COL_PRICE) = pdata(GRID_DATA.COL_PRICE) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_PRICE)) & "|"
      
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            pdata(GRID_DATA_E.COL_F128_D_ID) = pdata(GRID_DATA_E.COL_F128_D_ID) & _
            mCArray.data(i, GRID_DATA_E.COL_F128_D_ID) & "|"
            
            pdata(GRID_DATA_E.COL_F101_D_ID) = pdata(GRID_DATA_E.COL_F101_D_ID) & _
            mCArray.data(i, GRID_DATA_E.COL_F101_D_ID) & "|"
            
            pdata(GRID_DATA_E.COL_UNIT_ID) = pdata(GRID_DATA_E.COL_UNIT_ID) & _
            mCArray.data(i, GRID_DATA_E.COL_UNIT_ID) & "|"
            
            pdata(GRID_DATA_E.COL_ORDER_DETAIL) = pdata(GRID_DATA_E.COL_ORDER_DETAIL) & _
            mCArray.data(i, GRID_DATA_E.COL_ORDER_DETAIL) & "|"
            
            pdata(GRID_DATA_E.COL_PC_COUNTRY) = pdata(GRID_DATA_E.COL_PC_COUNTRY) & _
            mCArray.data(i, GRID_DATA_E.COL_PC_COUNTRY) & "|"
            
            pdata(GRID_DATA_E.COL_EQ_TYPE_CODE) = pdata(GRID_DATA_E.COL_EQ_TYPE_CODE) & _
            mCArray.data(i, GRID_DATA_E.COL_EQ_TYPE_CODE) & "|"
            
            pdata(GRID_DATA_E.COL_EQ_MAKE_CODE) = pdata(GRID_DATA_E.COL_EQ_MAKE_CODE) & _
            mCArray.data(i, GRID_DATA_E.COL_EQ_MAKE_CODE) & "|"
            
            pdata(GRID_DATA_E.COL_EQ_MODEL_CODE) = pdata(GRID_DATA_E.COL_EQ_MODEL_CODE) & _
            mCArray.data(i, GRID_DATA_E.COL_EQ_MODEL_CODE) & "|"
            
         Case gAppType.App_Part_Type_P
            pdata(GRID_DATA_P.COL_F128_P_ID) = pdata(GRID_DATA_P.COL_F128_P_ID) & _
            mCArray.data(i, GRID_DATA_P.COL_F128_P_ID) & "|"
         
            pdata(GRID_DATA_P.COL_F101_P_ID) = pdata(GRID_DATA_P.COL_F101_P_ID) & _
            mCArray.data(i, GRID_DATA_P.COL_F101_P_ID) & "|"
            
            pdata(GRID_DATA_P.COL_UNIT_ID) = pdata(GRID_DATA_P.COL_UNIT_ID) & _
            mCArray.data(i, GRID_DATA_P.COL_UNIT_ID) & "|"
            
            pdata(GRID_DATA_P.COL_ORDER_DETAIL) = pdata(GRID_DATA_P.COL_ORDER_DETAIL) & _
            mCArray.data(i, GRID_DATA_P.COL_ORDER_DETAIL) & "|"
            
            pdata(GRID_DATA_P.COL_PC_COUNTRY) = pdata(GRID_DATA_P.COL_PC_COUNTRY) & _
            mCArray.data(i, GRID_DATA_P.COL_PC_COUNTRY) & "|"
            
            pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) & _
            mCArray.data(i, GRID_DATA_P.COL_ASSET_OFF_EQ_ID) & "|"
            
            pdata(GRID_DATA_P.COL_OFF_EQ_PROPERTY) = pdata(GRID_DATA_P.COL_OFF_EQ_PROPERTY) & _
            mCArray.data(i, GRID_DATA_P.COL_OFF_EQ_PROPERTY) & "|"
            
            pdata(GRID_DATA_P.COL_OFF_EQ_MODEL) = pdata(GRID_DATA_P.COL_OFF_EQ_MODEL) & _
            mCArray.data(i, GRID_DATA_P.COL_OFF_EQ_MODEL) & "|"
            
         Case gAppType.App_Part_Type_S
            pdata(GRID_DATA_S.COL_F128_S_ID) = pdata(GRID_DATA_S.COL_F128_S_ID) & _
            mCArray.data(i, GRID_DATA_S.COL_F128_S_ID) & "|"
         
            pdata(GRID_DATA_S.COL_F101_S_ID) = pdata(GRID_DATA_S.COL_F101_S_ID) & _
            mCArray.data(i, GRID_DATA_S.COL_F101_S_ID) & "|"
            
            pdata(GRID_DATA.COL_UNIT_NAME) = pdata(GRID_DATA.COL_UNIT_NAME) & _
            mCArray.data(i, GRID_DATA.COL_UNIT_NAME) & "|"
            
            pdata(GRID_DATA_S.COL_OFF_EQ_ID) = pdata(GRID_DATA_S.COL_OFF_EQ_ID) & _
            mCArray.data(i, GRID_DATA_S.COL_OFF_EQ_ID) & "|"
            
            pdata(GRID_DATA_S.COL_SERVICE_DESC_INS) = pdata(GRID_DATA_S.COL_SERVICE_DESC_INS) & _
            mCArray.data(i, GRID_DATA_S.COL_SERVICE_DESC_INS) & "|"
      End Select
   Next
   
   f128_data.SET_F128_NO = txtF128.Text
   f128_data.SET_F128_DATE = DateDMY2YMD(mskF128.Text)
   f128_data.SET_PAY_TYPE = IIf(chkPayType.value = Checked, E11_PAY_TYPE_PERIOD, E11_PAY_TYPE_FULL)
   f128_data.SET_AUTH_NAME = cboAuthName.Text
   f128_data.SET_AUTH_POS = txtAuthPos.Text
   f128_data.SET_CONSIGN_LOC = txtConLocation.Text
   f128_data.SET_CONSIGN_PERIOD = txtConPeriod.Text
   f128_data.SET_CONSIGN_PERIOD_TYPE = cboConPeriod.ValueStr
   f128_data.SET_REF_DESC = txtRefDesc.Text
   f128_data.SET_CONSIGN_DATE_FR = DateDMY2YMD(mskConsignDateFr.Text)
   f128_data.SET_CONSIGN_DATE_TO = DateDMY2YMD(mskConsignDateTo.Text)
   f128_data.SET_FINE_PERCENT = IIf(blnParyTypeS, txtFinePercentNS.Text, txtFinePercentB.Text)
   f128_data.SET_FINE_PERDAY = txtFinePercentS.Text
   f128_data.SET_DESC1 = txtDESC1.Text
   f128_data.SET_DESC2 = txtDESC2.Text
   f128_data.SET_REMARK1 = txtRemark1.Text
   f128_data.SET_REMARK2 = txtRemark2.Text
   f128_data.SET_REMARK3 = txtRemark3.Text
   f128_data.SET_REMARK4 = txtRemark4.Text
   f128_data.SET_GFMIS_ACC_NO = txtGFMISAccNo.Text
   f128_data.SET_GFMIS_ACC_NAME = txtGFMISAccName.Text
   f128_data.SET_GFMIS_BANK_NAME = txtGFMISBankName.Text
   
   f128_data.SET_REC_COUNT_D = mCArray.ItemCount
   f128_data.SET_F128_ORDER_NO = pdata(GRID_DATA.COL_F128_ORDER_NO)
   f128_data.SET_QUANTITY = pdata(GRID_DATA.COL_QUANTITY)
   f128_data.SET_PRICE = pdata(GRID_DATA.COL_PRICE)

   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         f128_data.SET_F128_D_ID = pdata(GRID_DATA_E.COL_F128_D_ID)
         f128_data.SET_F101_D_ID = pdata(GRID_DATA_E.COL_F101_D_ID)
         f128_data.SET_UNIT_ID = pdata(GRID_DATA_E.COL_UNIT_ID)
         f128_data.SET_ORDER_DETAIL = pdata(GRID_DATA_E.COL_ORDER_DETAIL)
         f128_data.SET_PC_COUNTRY = pdata(GRID_DATA_E.COL_PC_COUNTRY)
         f128_data.SET_EQ_TYPE_CODE = pdata(GRID_DATA_E.COL_EQ_TYPE_CODE)
         f128_data.SET_EQ_MAKE_CODE = pdata(GRID_DATA_E.COL_EQ_MAKE_CODE)
         f128_data.SET_EQ_MODEL_CODE = pdata(GRID_DATA_E.COL_EQ_MODEL_CODE)
         
      Case gAppType.App_Part_Type_P
         f128_data.SET_F128_D_ID = pdata(GRID_DATA_P.COL_F128_P_ID)
         f128_data.SET_F101_D_ID = pdata(GRID_DATA_P.COL_F101_P_ID)
         f128_data.SET_UNIT_ID = pdata(GRID_DATA_P.COL_UNIT_ID)
         f128_data.SET_ORDER_DETAIL = pdata(GRID_DATA_P.COL_ORDER_DETAIL)
         f128_data.SET_PC_COUNTRY = pdata(GRID_DATA_P.COL_PC_COUNTRY)
         f128_data.SET_ASSET_OFF_EQ_ID = pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_ID)
         f128_data.SET_OFF_EQ_PROPERTY = pdata(GRID_DATA_P.COL_OFF_EQ_PROPERTY)
         f128_data.SET_OFF_EQ_MODEL = pdata(GRID_DATA_P.COL_OFF_EQ_MODEL)
         
      Case gAppType.App_Part_Type_S
         f128_data.SET_F128_D_ID = pdata(GRID_DATA_S.COL_F128_S_ID)
         f128_data.SET_F101_D_ID = pdata(GRID_DATA_S.COL_F101_S_ID)
         f128_data.SET_OFF_EQ_ID = pdata(GRID_DATA_S.COL_OFF_EQ_ID)
         f128_data.SET_UNIT_NAME = pdata(GRID_DATA.COL_UNIT_NAME)
         f128_data.SET_SERVICE_DESC_INS = pdata(GRID_DATA_S.COL_SERVICE_DESC_INS)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI(Optional ByVal typeUI As TYPE_UI = TYPE_UI.ALL)
On Error GoTo ErrHandle
   
   Select Case typeUI
      Case TYPE_UI.ALL
         Dim i As Integer
         Dim pdata() As String
         Dim tmpData() As String
         
         txtF128.Text = f128_data.GET_F128_NO
         mskF128 = ThaiDate(f128_data.GET_F128_DATE, , True)
         
         cboAuthName.Text = f128_data.GET_AUTH_NAME
         txtAuthPos.Text = f128_data.GET_AUTH_POS
         
         txtConLocation.Text = f128_data.GET_CONSIGN_LOC
         chkPayType.value = IIf(f128_data.GET_PAY_TYPE = E11_PAY_TYPE_PERIOD, Checked, Unchecked)
         
         txtFinePercentS.Text = f128_data.GET_FINE_PERDAY
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
               txtFinePercentB.Text = f128_data.GET_FINE_PERCENT
            Case gAppType.App_Part_Type_S
               txtFinePercentNS.Text = f128_data.GET_FINE_PERCENT
         End Select
         
         txtDESC1.Text = f128_data.GET_DESC1
         txtDESC2.Text = f128_data.GET_DESC2
         
         txtRemark1.Text = f128_data.GET_REMARK1
         txtRemark2.Text = f128_data.GET_REMARK2
         txtRemark3.Text = f128_data.GET_REMARK3
         txtRemark4.Text = f128_data.GET_REMARK4
         
         txtGFMISAccNo.Text = f128_data.GET_GFMIS_ACC_NO
         txtGFMISAccName.Text = f128_data.GET_GFMIS_ACC_NAME
         txtGFMISBankName.Text = f128_data.GET_GFMIS_BANK_NAME
         
         mCArray.Clear
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               ReDim pdata(GRID_DATA_E.COL_COUNT) As String
               
            Case gAppType.App_Part_Type_P
               ReDim pdata(GRID_DATA_P.COL_COUNT) As String
               
            Case gAppType.App_Part_Type_S
               ReDim pdata(GRID_DATA_S.COL_COUNT) As String
         End Select
         
         For i = 1 To f128_data.GET_F128_ARRAY_D.ItemCount
            If Not f128_data.GetRowDataDetail(tmpData, i) Then GoTo BEFORE_EXIT
            pdata(GRID_DATA.COL_F128_ORDER_NO) = Format_Number(tmpData(GET_F128.COL_F128_ORDER_NO), 0)
            pdata(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(GET_F128.COL_QUANTITY), 0)
            pdata(GRID_DATA.COL_UNIT_NAME) = tmpData(GET_F128.COL_UNIT_NAME)
            pdata(GRID_DATA.COL_PRICE) = Format_Number(tmpData(GET_F128.COL_PRICE))
            pdata(GRID_DATA.COL_TOTAL_PRICE) = Format_Number(val(tmpData(GET_F128.COL_PRICE)) * val(tmpData(GET_F128.COL_QUANTITY)))
            
            Select Case gCurrAppPartType
               Case gAppType.App_Part_Type_E
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(GET_F128_E.COL_ORDER_DETAIL) <> "", tmpData(GET_F128_E.COL_ORDER_DETAIL), tmpData(GET_F128_E.COL_EQ_TYPE_NAME))
                  pdata(GRID_DATA_E.COL_F128_D_ID) = tmpData(GET_F128_E.COL_F128_D_ID)
                  pdata(GRID_DATA_E.COL_F101_D_ID) = tmpData(GET_F128_E.COL_F101_D_ID)
                  pdata(GRID_DATA_E.COL_UNIT_ID) = tmpData(GET_F128_E.COL_UNIT_ID)
                  pdata(GRID_DATA_E.COL_ORDER_DETAIL) = tmpData(GET_F128_E.COL_ORDER_DETAIL)
                  pdata(GRID_DATA_E.COL_PC_COUNTRY) = tmpData(GET_F128_E.COL_PC_COUNTRY)
                  pdata(GRID_DATA_E.COL_EQ_TYPE_CODE) = tmpData(GET_F128_E.COL_EQ_TYPE_CODE)
                  pdata(GRID_DATA_E.COL_EQ_TYPE_NAME) = tmpData(GET_F128_E.COL_EQ_TYPE_NAME)
                  pdata(GRID_DATA_E.COL_EQ_MAKE_CODE) = tmpData(GET_F128_E.COL_EQ_MAKE_CODE)
                  pdata(GRID_DATA_E.COL_EQ_MAKE_NAME) = tmpData(GET_F128_E.COL_EQ_MAKE_NAME)
                  pdata(GRID_DATA_E.COL_EQ_MODEL_CODE) = tmpData(GET_F128_E.COL_EQ_MODEL_CODE)
                  pdata(GRID_DATA_E.COL_EQ_MODEL_NAME) = tmpData(GET_F128_E.COL_EQ_MODEL_NAME)
                  
               Case gAppType.App_Part_Type_P
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(GET_F128_P.COL_ORDER_DETAIL) <> "", tmpData(GET_F128_P.COL_ORDER_DETAIL), tmpData(GET_F128_P.COL_ASSET_OFF_EQ_NAME))
                  pdata(GRID_DATA_P.COL_F128_P_ID) = tmpData(GET_F128_P.COL_F128_P_ID)
                  pdata(GRID_DATA_P.COL_F101_P_ID) = tmpData(GET_F128_P.COL_F101_P_ID)
                  pdata(GRID_DATA_P.COL_UNIT_ID) = tmpData(GET_F128_P.COL_UNIT_ID)
                  pdata(GRID_DATA_P.COL_ORDER_DETAIL) = tmpData(GET_F128_P.COL_ORDER_DETAIL)
                  pdata(GRID_DATA_P.COL_PC_COUNTRY) = tmpData(GET_F128_P.COL_PC_COUNTRY)
                  pdata(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = tmpData(GET_F128_P.COL_OFF_EQ_TYPE_CODE)
                  pdata(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = tmpData(GET_F128_P.COL_OFF_EQ_TYPE_NAME)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = tmpData(GET_F128_P.COL_ASSET_OFF_EQ_ID)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = tmpData(GET_F128_P.COL_ASSET_OFF_EQ_CODE)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = tmpData(GET_F128_P.COL_ASSET_OFF_EQ_NAME)
                  pdata(GRID_DATA_P.COL_OFF_EQ_PROPERTY) = tmpData(GET_F128_P.COL_OFF_EQ_PROPERTY)
                  pdata(GRID_DATA_P.COL_OFF_EQ_MODEL) = tmpData(GET_F128_P.COL_OFF_EQ_MODEL)
            
               Case gAppType.App_Part_Type_S
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = tmpData(GET_F128_S.COL_SERVICE_DESC)
                  pdata(GRID_DATA_S.COL_F128_S_ID) = tmpData(GET_F128_S.COL_F128_S_ID)
                  pdata(GRID_DATA_S.COL_F101_S_ID) = tmpData(GET_F128_S.COL_F101_S_ID)
                  pdata(GRID_DATA_S.COL_OFF_EQ_ID) = tmpData(GET_F128_S.COL_OFF_EQ_ID)
                  pdata(GRID_DATA_S.COL_SERVICE_DESC) = tmpData(GET_F128_S.COL_SERVICE_DESC)
                  pdata(GRID_DATA_S.COL_SERVICE_DESC_INS) = tmpData(GET_F128_S.COL_SERVICE_DESC_INS)
            End Select
            
            If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
         Next
         
         mCGridEx.Rebind
         
         txtCreateUser.Text = f128_data.GET_CREATE_USER
         txtCreateDatetime.Text = ThaiDate(f128_data.GET_CREATE_DATETIME)
         txtUpdateUser.Text = f128_data.GET_UPDATE_USER
         txtUpdateDatetime.Text = ThaiDate(f128_data.GET_UPDATE_DATETIME)
         
         Call SetUI(F101)
         Call SetUI(SUPPLIER)
         Call SetUI(GRID_SELECT)
         
      Case TYPE_UI.F101
         txtF101No.Text = f128_data.GET_F101_NO
         txtF101Date.Text = ThaiDate(f128_data.GET_F101_DATE, , True)
         
         Select Case f128_data.GET_VAT_TYPE
            Case gVatType.IncVat
               txtVatType.Text = gVatType.IncVatShortName
            
            Case gVatType.ExcVat
               txtVatType.Text = gVatType.ExcVatShortName
            
            Case gVatType.NoVat
               txtVatType.Text = gVatType.NoVatShortName
         End Select
         
         txtVat.Text = f128_data.GET_VAT_RATE
         txtRefDesc.Text = f128_data.GET_REF_DESC
         Call SetUI(CONSIGN)
         
      Case TYPE_UI.F101_ARRAY
         mCArray.Clear
         
         txtRefDesc.Text = f128_data.GET_F101_NO
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               ReDim pdata(GRID_DATA_E.COL_COUNT) As String
               
            Case gAppType.App_Part_Type_P
               ReDim pdata(GRID_DATA_P.COL_COUNT) As String
            
            Case gAppType.App_Part_Type_S
               ReDim pdata(GRID_DATA_S.COL_COUNT) As String
         End Select
         
         For i = 1 To f128_data.GET_F128_ARRAY_D.ItemCount
            If Not f128_data.GetRowDataDetail(tmpData, i) Then GoTo BEFORE_EXIT
            pdata(GRID_DATA.COL_F128_ORDER_NO) = Format_Number(tmpData(GET_REFF101.COL_F101_ORDER_NO), 0)
            pdata(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(GET_REFF101.COL_QUANTITY), 0)
            pdata(GRID_DATA.COL_UNIT_NAME) = tmpData(GET_REFF101.COL_UNIT_NAME)
            pdata(GRID_DATA.COL_PRICE) = Format_Number(tmpData(GET_REFF101.COL_PRICE))
            pdata(GRID_DATA.COL_TOTAL_PRICE) = Format_Number(val(tmpData(GET_REFF101.COL_PRICE)) * val(tmpData(GET_REFF101.COL_QUANTITY)))
            
            Select Case gCurrAppPartType
               Case gAppType.App_Part_Type_E
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(GET_REFF101_E.COL_ORDER_DETAIL) <> "", tmpData(GET_REFF101_E.COL_ORDER_DETAIL), tmpData(GET_REFF101_E.COL_EQ_TYPE_NAME))
                  pdata(GRID_DATA_E.COL_F101_D_ID) = tmpData(GET_REFF101_E.COL_F101_D_ID)
                  pdata(GRID_DATA_E.COL_UNIT_ID) = tmpData(GET_REFF101_E.COL_UNIT_ID)
                  pdata(GRID_DATA_E.COL_ORDER_DETAIL) = tmpData(GET_REFF101_E.COL_ORDER_DETAIL)
                  pdata(GRID_DATA_E.COL_EQ_TYPE_CODE) = tmpData(GET_REFF101_E.COL_EQ_TYPE_CODE)
                  pdata(GRID_DATA_E.COL_EQ_TYPE_NAME) = tmpData(GET_REFF101_E.COL_EQ_TYPE_NAME)
                  
               Case gAppType.App_Part_Type_P
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = IIf(tmpData(GET_REFF101_P.COL_ORDER_DETAIL) <> "", tmpData(GET_REFF101_P.COL_ORDER_DETAIL), tmpData(GET_REFF101_P.COL_ASSET_OFF_EQ_NAME))
                  pdata(GRID_DATA_P.COL_F101_P_ID) = tmpData(GET_REFF101_P.COL_F101_P_ID)
                  pdata(GRID_DATA_P.COL_UNIT_ID) = tmpData(GET_REFF101_P.COL_UNIT_ID)
                  pdata(GRID_DATA_P.COL_ORDER_DETAIL) = tmpData(GET_REFF101_P.COL_ORDER_DETAIL)
                  pdata(GRID_DATA_P.COL_OFF_EQ_TYPE_CODE) = tmpData(GET_REFF101_P.COL_OFF_EQ_TYPE_CODE)
                  pdata(GRID_DATA_P.COL_OFF_EQ_TYPE_NAME) = tmpData(GET_REFF101_P.COL_OFF_EQ_TYPE_NAME)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_ID) = tmpData(GET_REFF101_P.COL_ASSET_OFF_EQ_ID)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_CODE) = tmpData(GET_REFF101_P.COL_ASSET_OFF_EQ_CODE)
                  pdata(GRID_DATA_P.COL_ASSET_OFF_EQ_NAME) = tmpData(GET_REFF101_P.COL_ASSET_OFF_EQ_NAME)
            
               Case gAppType.App_Part_Type_S
                  pdata(GRID_DATA.COL_ORDER_DETAIL_GRID) = tmpData(GET_REFF101_S.COL_SERVICE_DESC)
                  pdata(GRID_DATA_S.COL_F101_S_ID) = tmpData(GET_REFF101_S.COL_F101_S_ID)
                  pdata(GRID_DATA_S.COL_OFF_EQ_ID) = tmpData(GET_REFF101_S.COL_OFF_EQ_ID)
                  pdata(GRID_DATA_S.COL_SERVICE_DESC) = tmpData(GET_REFF101_S.COL_SERVICE_DESC)
                  pdata(GRID_DATA_S.COL_SERVICE_DESC_INS) = tmpData(GET_REFF101_S.COL_SERVICE_DESC_INS)
            End Select
            
            If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
         Next
         
         mCGridEx.Rebind
         
      Case TYPE_UI.CONSIGN
         txtConPeriod.Text = f128_data.GET_CONSIGN_PERIOD
         
         Select Case f128_data.GET_CONSIGN_PERIOD_TYPE
            Case gExpectDate.Working
               cboConPeriod.Text = gExpectDate.WorkingName
               mskConsignDateFr.Text = gConstMskDate
               mskConsignDateTo.Text = gConstMskDate
               
            Case gExpectDate.NonWorking
               cboConPeriod.Text = gExpectDate.NonWorkingName
               mskConsignDateFr.Text = gConstMskDate
               mskConsignDateTo.Text = gConstMskDate
               
            Case gExpectDate.Date
               cboConPeriod.Text = gExpectDate.DateName
               mskConsignDateFr.Text = ThaiDate(f128_data.GET_CONSIGN_DATE_FR, , True)
               mskConsignDateTo.Text = ThaiDate(f128_data.GET_CONSIGN_DATE_TO, , True)
         End Select
         
      Case TYPE_UI.SUPPLIER
         txtSupplierCode.Text = f128_data.GET_SUPPLIER_CODE
         txtSupplierName.Text = f128_data.GET_SUPPLIER_NAME
         txtSupplierAddr.Text = f128_data.GET_ADDRESS
         
      Case TYPE_UI.EQUIP
         txtEqMakeCode.Text = f128_data.GET_EQ_MAKE_CODE
         txtEqMakeName.Text = f128_data.GET_EQ_MAKE_NAME
         txtEqModelCode.Text = f128_data.GET_EQ_MODEL_CODE
         txtEqModelName.Text = f128_data.GET_EQ_MODEL_NAME
         
      Case TYPE_UI.GRID_SELECT
         Dim rowSelect As Integer
         
         Select Case gCurrAppPartType
            Case gAppType.App_Part_Type_E
               If grdDataE.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
               
               rowSelect = grdDataE.row
               
               txtOrderDetailE.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_ORDER_DETAIL)
               txtEqTypeCode.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_TYPE_CODE)
               txtEqTypeName.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_TYPE_NAME)
               txtEqMakeCode.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_MAKE_CODE)
               txtEqMakeName.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_MAKE_NAME)
               txtEqModelCode.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_MODEL_CODE)
               txtEqModelName.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_EQ_MODEL_NAME)
               txtQuantityE.Text = mCArray.data(rowSelect, GRID_DATA.COL_QUANTITY)
               txtUnitNameE.Text = mCArray.data(rowSelect, GRID_DATA.COL_UNIT_NAME)
               txtPriceE.Text = mCArray.data(rowSelect, GRID_DATA.COL_PRICE)
               txtTotPriceE.Text = mCArray.data(rowSelect, GRID_DATA.COL_TOTAL_PRICE)
               txtCountryE.Text = mCArray.data(rowSelect, GRID_DATA_E.COL_PC_COUNTRY)
               
            Case gAppType.App_Part_Type_P
               If grdDataP.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
               
               rowSelect = grdDataP.row
               
               txtOrderDetailP.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ORDER_DETAIL)
               txtOffEqTypeCode.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_TYPE_CODE)
               txtOffEqTypeName.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_TYPE_NAME)
               txtAssetEqCode.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ASSET_OFF_EQ_CODE)
               txtAssetEqName.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_ASSET_OFF_EQ_NAME)
               txtOffEqProperty.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_PROPERTY)
               txtOffEqModel.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_OFF_EQ_MODEL)
               txtQuantityP.Text = mCArray.data(rowSelect, GRID_DATA.COL_QUANTITY)
               txtUnitNameP.Text = mCArray.data(rowSelect, GRID_DATA.COL_UNIT_NAME)
               txtPriceP.Text = mCArray.data(rowSelect, GRID_DATA.COL_PRICE)
               txtTotPriceP.Text = mCArray.data(rowSelect, GRID_DATA.COL_TOTAL_PRICE)
               txtCountryP.Text = mCArray.data(rowSelect, GRID_DATA_P.COL_PC_COUNTRY)
         
            Case gAppType.App_Part_Type_S
               If grdDataS.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
         
               rowSelect = grdDataS.row
         
               txtOrderDetailS.Text = mCArray.data(rowSelect, GRID_DATA_S.COL_SERVICE_DESC)
               txtQuantityS.Text = mCArray.data(rowSelect, GRID_DATA.COL_QUANTITY)
               txtUnitNameS.Text = mCArray.data(rowSelect, GRID_DATA.COL_UNIT_NAME)
               txtPriceS.Text = mCArray.data(rowSelect, GRID_DATA.COL_PRICE)
               txtTotPriceS.Text = mCArray.data(rowSelect, GRID_DATA.COL_TOTAL_PRICE)
         End Select
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Function LstF101() As Boolean
On Error GoTo ErrHandle
   
   LstF101 = False
   
   Dim frmSrh As frmEMSSB04
   Set frmSrh = New frmEMSSB04
   
   Call Load(frmSrh)
   frmSrh.SET_BLN_F128 = True
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f128_data.SET_F101_ID = frmSrh.GET_F101_ID
   f128_data.SET_F101_NO = frmSrh.GET_F101_NO
   f128_data.SET_F101_DATE = frmSrh.GET_F101_DATE
   
   Set frmSrh = Nothing
   
   LstF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF101")
   Err.Raise gErrhandler.LastErrNo, "LstF101", gErrhandler.LastErrMsg
End Function

Private Function GetRefF101(ByVal f101_no As String) As Boolean
On Error GoTo ErrHandle
   
   GetRefF101 = False
   
   If Not f128_service.GetRefF101(f101_no, f128_data) Then GoTo BEFORE_EXIT
   
   GetRefF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF101")
   Err.Raise gErrhandler.LastErrNo, "GetRefF101", gErrhandler.LastErrMsg
End Function

Private Function LstSupplier() As Boolean
On Error GoTo ErrHandle
   
   LstSupplier = False
   
   Dim frmSrh As frmACCL005
   Set frmSrh = New frmACCL005
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.P_SELECTED Then GoTo BEFORE_EXIT
   txtSupplierCode.Text = frmSrh.P_SUPPLIER_CODE
   
   LstSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstSupplier")
   Err.Raise gErrhandler.LastErrNo, "LstSupplier", gErrhandler.LastErrMsg
End Function

Private Function GetSupplier(ByVal supplier_no As String) As Boolean
On Error GoTo ErrHandle
   
   GetSupplier = False
   
   If Not f128_service.GetSupplier(supplier_no, f128_data) Then GoTo BEFORE_EXIT
   
   GetSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

Private Function LstEqMake() As Boolean
On Error GoTo ErrHandle
   
   LstEqMake = False
   
   Dim frmSrh As frmEMSS130
   Set frmSrh = New frmEMSS130
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If frmSrh.SelectCancel Then GoTo BEFORE_EXIT
   f128_data.SET_EQ_MAKE_CODE = frmSrh.gBrandId
   f128_data.SET_EQ_MAKE_NAME = frmSrh.gBrandName
   f128_data.SET_EQ_MODEL_CODE = ""
   f128_data.SET_EQ_MODEL_NAME = ""
   
   Set frmSrh = Nothing
   
   LstEqMake = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstEqMake")
   Err.Raise gErrhandler.LastErrNo, "LstEqMake", gErrhandler.LastErrMsg
End Function

Private Function GetEqMake(ByVal eq_make_code As String) As Boolean
On Error GoTo ErrHandle
   
   GetEqMake = False
   
   If Not f128_service.GetEquipMake(eq_make_code, f128_data) Then GoTo BEFORE_EXIT
   
   GetEqMake = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEqMake")
   Err.Raise gErrhandler.LastErrNo, "GetEqMake", gErrhandler.LastErrMsg
End Function

Private Function LstEqModel() As Boolean
On Error GoTo ErrHandle
   
   LstEqModel = False
   
   Dim frmSrh As frmEMSS135
   Set frmSrh = New frmEMSS135
   
   frmSrh.eq_make_code = f128_data.GET_EQ_MAKE_CODE
   frmSrh.EQ_MAKE_NAME = f128_data.GET_EQ_MAKE_NAME
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If frmSrh.SelectCancel Then GoTo BEFORE_EXIT
   f128_data.SET_EQ_MODEL_CODE = frmSrh.eq_model_code
   f128_data.SET_EQ_MODEL_NAME = frmSrh.EQ_MODEL_NAME
                                                                                                                                                                                                
   Set frmSrh = Nothing
   
   LstEqModel = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstEqModel")
   Err.Raise gErrhandler.LastErrNo, "LstEqModel", gErrhandler.LastErrMsg
End Function

Private Function GetEqModel(ByVal eq_make_code As String, eq_model_code As String) As Boolean
On Error GoTo ErrHandle
   
   GetEqModel = False
   
   If Not f128_service.GetEquipModel(eq_make_code, eq_model_code, f128_data) Then GoTo BEFORE_EXIT
   
   GetEqModel = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEqModel")
   Err.Raise gErrhandler.LastErrNo, "GetEqModel", gErrhandler.LastErrMsg
End Function

Private Function LstF128() As Boolean
On Error GoTo ErrHandle
   
   LstF128 = False
   
   Dim frmSrh As frmEMSSB26
   Set frmSrh = New frmEMSSB26
   
   frmSrh.SET_BLN_F128 = True
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f128_data.SET_F128_NO = frmSrh.GET_F128_NO
   
   LstF128 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF128")
   Err.Raise gErrhandler.LastErrNo, "LstF128", gErrhandler.LastErrMsg
End Function

Private Function GetF128() As Boolean
On Error GoTo ErrHandle
   
   GetF128 = False
   
   If Not f128_service.GetF128(f128_data) Then GoTo BEFORE_EXIT
   f128_data.SET_LAST_F128_NO = f128_data.GET_F128_NO
   
   GetF128 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF128")
   Err.Raise gErrhandler.LastErrNo, "GetF128", gErrhandler.LastErrMsg
End Function

Private Function DeleteF128() As Boolean
On Error GoTo ErrHandle
    
   DeleteF128 = False
    
   If Not f128_service.DelF128(f128_data) Then GoTo BEFORE_EXIT

   DeleteF128 = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF128")
   Err.Raise gErrhandler.LastErrNo, "DeleteF128", gErrhandler.LastErrMsg
End Function

Private Function SaveF128() As Boolean
On Error GoTo ErrHandle
    
    SaveF128 = False
        
        Select Case FormMode
            Case Enum_ScrMode.Add
                If Not f128_service.InsF128(f128_data) Then GoTo BEFORE_EXIT
            
            Case Enum_ScrMode.edit
                If Not f128_service.UpdF128(f128_data) Then GoTo BEFORE_EXIT
        End Select

    SaveF128 = True
    
BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SaveF128")
    Err.Raise gErrhandler.LastErrNo, "SaveF128", gErrhandler.LastErrMsg
End Function

Private Sub ModifyGridData()
On Error GoTo ErrHandle
   
   Dim rowSelect As Integer
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If grdDataE.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
         rowSelect = grdDataE.row
         
         mCArray(rowSelect, GRID_DATA.COL_PRICE) = Format_Number(txtPriceE.Text)
         mCArray(rowSelect, GRID_DATA.COL_TOTAL_PRICE) = Format_Number(val(UnFormat_Number(txtPriceE.Text)) * val(UnFormat_Number(txtQuantityE.Text)))
         mCArray(rowSelect, GRID_DATA_E.COL_PC_COUNTRY) = txtCountryE.Text
         mCArray(rowSelect, GRID_DATA_E.COL_EQ_MAKE_CODE) = txtEqMakeCode.Text
         mCArray(rowSelect, GRID_DATA_E.COL_EQ_MAKE_NAME) = txtEqMakeName.Text
         mCArray(rowSelect, GRID_DATA_E.COL_EQ_MODEL_CODE) = txtEqModelCode.Text
         mCArray(rowSelect, GRID_DATA_E.COL_EQ_MODEL_NAME) = txtEqModelName.Text

      Case gAppType.App_Part_Type_P
         If grdDataP.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
         rowSelect = grdDataP.row
         
         mCArray(rowSelect, GRID_DATA.COL_PRICE) = Format_Number(txtPriceP.Text)
         mCArray(rowSelect, GRID_DATA.COL_TOTAL_PRICE) = Format_Number(val(UnFormat_Number(txtPriceP.Text)) * val(UnFormat_Number(txtQuantityP.Text)))
         mCArray(rowSelect, GRID_DATA_P.COL_PC_COUNTRY) = txtCountryP.Text
         mCArray(rowSelect, GRID_DATA_P.COL_OFF_EQ_PROPERTY) = txtOffEqProperty.Text
         mCArray(rowSelect, GRID_DATA_P.COL_OFF_EQ_MODEL) = txtOffEqModel.Text
         
      Case gAppType.App_Part_Type_S
         If grdDataS.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
         rowSelect = grdDataS.row
         
         mCArray(rowSelect, GRID_DATA.COL_PRICE) = Format_Number(txtPriceS.Text)
         mCArray(rowSelect, GRID_DATA.COL_TOTAL_PRICE) = Format_Number(val(UnFormat_Number(txtPriceS.Text)) * val(UnFormat_Number(txtQuantityS.Text)))
   End Select
   
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyGridData")
   Err.Raise gErrhandler.LastErrNo, "ModifyGridData", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateTotal()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim quantity As Integer
   Dim vatRate As Integer
   
   Dim totPriceNoVat As Double
   Dim totPrice As Double
   Dim totVatAmt As Double
   
   Dim priceAmtNoVat As Double
   Dim priceAmt As Double
   
   vatRate = val(txtVat.Text)
   
   For i = 1 To mCArray.ItemCount
      quantity = val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY)))
      priceAmt = val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_PRICE)))
      priceAmtNoVat = priceAmt
      
      Select Case f128_data.GET_VAT_TYPE
         Case gVatType.IncVat
            priceAmtNoVat = Round(((priceAmt * 100) / (100 + vatRate)), 2)

         Case gVatType.ExcVat
            priceAmt = Round((priceAmt * (100 + vatRate)) / 100, 2)
      End Select
      
      totPriceNoVat = totPriceNoVat + (priceAmtNoVat * quantity)
      totPrice = totPrice + (priceAmt * quantity)
      totVatAmt = totVatAmt + (priceAmt - priceAmtNoVat) * quantity
   Next

   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         txtTotAmtE.Text = Format_Number(totPriceNoVat)
         txtTotAmtNoVatE.Text = Format_Number(totPrice)
      
      Case gAppType.App_Part_Type_P
         txtTotAmtP.Text = Format_Number(totPriceNoVat)
         txtTotAmtNoVatP.Text = Format_Number(totPrice)
         
      Case gAppType.App_Part_Type_S
         txtTotAmtS.Text = Format_Number(totPriceNoVat)
         txtTotAmtNoVatS.Text = Format_Number(totPrice)
   End Select
   
   f128_data.SET_VAT_AMOUNT = totVatAmt
   f128_data.SET_TOT_AMOUNT = totPrice
   f128_data.SET_TOT_AMOUNT_NOVAT = totPriceNoVat
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Function ValidateForm() As Boolean
On Error GoTo ErrHandle
   
   ValidateForm = False
   
   Dim i As Integer
   Dim clsValidate As clsValidateCboOfficer
   
   If Not AccValidate_Lengh(txtF128.Text, lblF128.Caption, 1, txtF128.maxLength, True, True) Then
      mLock.UnlockUI
      If txtF128.Enabled And txtF128.Visible Then
         txtF128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskF128.Text, lblF128Date.Caption, True, True) Then
      mLock.UnlockUI
      If mskF128.Enabled And mskF128.Visible Then
         mskF128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If f128_data.GET_F101_ID = "" Then
      Call MsgBox(GetMsg(Missing_Data, "อ้างอิง พ.1-01") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskF128.Text, txtF101Date.Text, lblF128Date.Caption, "วันที่อ้างอิง พ.1-01", DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskF128.Enabled And mskF128.Visible Then
         mskF128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSupplierCode.Text, lblSupplier.Caption, 1, txtSupplierCode.maxLength, True, True) Then
      mLock.UnlockUI
      If Not tabMenu.Selected(MAIN_TAB) Then
         Call SetFrameSelect(MAIN_TAB)
      End If
      If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtSupplierName.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblSupplier.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If Not tabMenu.Selected(MAIN_TAB) Then
         Call SetFrameSelect(MAIN_TAB)
      End If
      If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboAuthName.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblAuthName) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If Not tabMenu.Selected(MAIN_TAB) Then
         Call SetFrameSelect(MAIN_TAB)
      End If
      If cboAuthName.Enabled And cboAuthName.Visible Then
         cboAuthName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Set clsValidate = New clsValidateCboOfficer
   clsValidate.GroupName = tabMenu.MenuName(MAIN_TAB)
   
   If Not clsValidate.AddCombo(cboAuthName, True) Then
      If Not tabMenu.Selected(MAIN_TAB) Then
         Call SetFrameSelect(MAIN_TAB)
      End If
      mLock.UnlockUI
      If cboAuthName.Enabled And cboAuthName.Visible Then
         cboAuthName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not clsValidate.Validate Then
      If Not tabMenu.Selected(MAIN_TAB) Then
         Call SetFrameSelect(MAIN_TAB)
      End If
      mLock.UnlockUI
      If cboAuthName.Enabled And cboAuthName.Visible Then
         cboAuthName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   Set clsValidate = Nothing
   
   If Not AccValidate_Lengh(txtAuthPos.Text, lblAuthPos.Caption, 1, txtAuthPos.maxLength, True, True) Then
      mLock.UnlockUI
      Call SetFrameSelect(MAIN_TAB)
      If txtAuthPos.Enabled And txtAuthPos.Visible Then
         txtAuthPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtConLocation.Text, lblConLocation.Caption, 1, txtConLocation.maxLength, True, True) Then
      mLock.UnlockUI
      If Not tabMenu.Selected(AGREEMENT) Then
         Call SetFrameSelect(AGREEMENT)
      End If
      If txtConLocation.Enabled And txtConLocation.Visible Then
         txtConLocation.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboConPeriod.Text = "" Then
      If Not AccValidate_Number(txtConPeriod.Text, lblConPeriod.Caption, True, True) Then
         mLock.UnlockUI
         If Not tabMenu.Selected(AGREEMENT) Then
            Call SetFrameSelect(AGREEMENT)
         End If
         If txtConPeriod.Enabled And txtConPeriod.Visible Then
            txtConPeriod.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
         
      Call MsgBox(GetMsg(Missing_Data, "ประเภทวันระยะเวลาส่งมอบ") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If Not tabMenu.Selected(AGREEMENT) Then
         Call SetFrameSelect(AGREEMENT)
      End If
      If cboConPeriod.Enabled And cboConPeriod.Visible Then
         cboConPeriod.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboConPeriod.ValueStr
      Case gExpectDate.Working, gExpectDate.NonWorking
         If Not AccValidate_Number(txtConPeriod.Text, lblConPeriod.Caption, True, True) Then
            mLock.UnlockUI
            If Not tabMenu.Selected(AGREEMENT) Then
               Call SetFrameSelect(AGREEMENT)
            End If
            If txtConPeriod.Enabled And txtConPeriod.Visible Then
               txtConPeriod.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      
      Case gExpectDate.Date
         If Not AccValidate_Date(mskConsignDateFr.Text, lblConsignDateFr.Caption, True, False) Then
            mLock.UnlockUI
            If Not tabMenu.Selected(AGREEMENT) Then
               Call SetFrameSelect(AGREEMENT)
            End If
            If mskConsignDateFr.Enabled And mskConsignDateFr.Visible Then
               mskConsignDateFr.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_Compare(mskConsignDateFr.Text, mskF128.Text, lblConsignDateFr.Caption, lblF128Date.Caption & "ใบสั่งซื้อ/สั่งจ้าง", DATECMP_LESSER) Then
            mLock.UnlockUI
            If Not tabMenu.Selected(AGREEMENT) Then
               Call SetFrameSelect(AGREEMENT)
            End If
            If mskConsignDateFr.Enabled And mskConsignDateFr.Visible Then
               mskConsignDateFr.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskConsignDateTo.Text, "วันที่ส่งมอบ" & lblConsignDateTo.Caption, True, False) Then
            mLock.UnlockUI
            If Not tabMenu.Selected(AGREEMENT) Then
               Call SetFrameSelect(AGREEMENT)
            End If
            If mskConsignDateTo.Enabled And mskConsignDateTo.Visible Then
               mskConsignDateTo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_Compare(mskConsignDateTo.Text, mskF128.Text, "วันที่ส่งมอบ" & lblConsignDateTo.Caption, lblF128Date.Caption & "ใบสั่งซื้อ/สั่งจ้าง", DATECMP_LESSER) Then
            mLock.UnlockUI
            If Not tabMenu.Selected(AGREEMENT) Then
               Call SetFrameSelect(AGREEMENT)
            End If
            If mskConsignDateTo.Enabled And mskConsignDateTo.Visible Then
               mskConsignDateTo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_Compare(mskConsignDateFr.Text, mskConsignDateTo.Text, lblConsignDateFr.Caption, "วันที่ส่งมอบ" & lblConsignDateTo.Caption, DATECMP_GREATER) Then
            mLock.UnlockUI
            If Not tabMenu.Selected(AGREEMENT) Then
               Call SetFrameSelect(AGREEMENT)
            End If
            If mskConsignDateFr.Enabled And mskConsignDateFr.Visible Then
               mskConsignDateFr.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   End Select
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         If Not AccValidate_Number(txtFinePercentB.Text, lblFinePercent.Caption, True, False) Then
            mLock.UnlockUI
            If Not tabMenu.Selected(AGREEMENT) Then
               Call SetFrameSelect(AGREEMENT)
            End If
            If txtFinePercentB.Enabled And txtFinePercentB.Visible Then
               txtFinePercentB.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   
      Case gAppType.App_Part_Type_S
         If Not AccValidate_Number(txtFinePercentS.Text, "อัตราค่าปรับ" & lblFinePercentS.Caption & lblFinePercentS_2.Caption, True, False) Then
            mLock.UnlockUI
            If Not tabMenu.Selected(AGREEMENT) Then
               Call SetFrameSelect(AGREEMENT)
            End If
            If txtFinePercentS.Enabled And txtFinePercentS.Visible Then
               txtFinePercentS.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Number(txtFinePercentNS.Text, "อัตราค่าปรับ" & lblFinePercentNS.Caption & lblFinePercentNS.Caption, True, False) Then
            mLock.UnlockUI
            If Not tabMenu.Selected(AGREEMENT) Then
               Call SetFrameSelect(AGREEMENT)
            End If
            If txtFinePercentNS.Enabled And txtFinePercentNS.Visible Then
               txtFinePercentNS.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   End Select
   
   For i = 1 To mCArray.ItemCount
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            If mCArray.data(i, GRID_DATA_E.COL_EQ_MAKE_CODE) = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblEqMake.Caption & "แถวที่ " & i) _
                                 , vbExclamation _
                                 , MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               grdDataE.row = i
               Call SetUI(GRID_SELECT)
               If txtEqMakeCode.Enabled And txtEqMakeCode.Visible Then
                  txtEqMakeCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If mCArray.data(i, GRID_DATA_E.COL_EQ_MAKE_CODE) = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblEqModel.Caption & "แถวที่ " & i) _
                                 , vbExclamation _
                                 , MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               grdDataE.row = i
               Call SetUI(GRID_SELECT)
               If txtEqModelCode.Enabled And txtEqModelCode.Visible Then
                  txtEqModelCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If mCArray.data(i, GRID_DATA.COL_PRICE) = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblPriceE.Caption & " แถวที่ " & i) _
                                 , vbExclamation _
                                 , MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               grdDataE.row = i
               Call SetUI(GRID_SELECT)
               If txtPriceE.Enabled And txtPriceE.Visible Then
                  txtPriceE.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         
         Case gAppType.App_Part_Type_P
            If mCArray.data(i, GRID_DATA.COL_PRICE) = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblPriceP.Caption & " แถวที่ " & i) _
                                 , vbExclamation _
                                 , MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               grdDataP.row = i
               Call SetUI(GRID_SELECT)
               If txtPriceP.Enabled And txtPriceP.Visible Then
                  txtPriceP.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
      End Select
   Next
   
   ValidateForm = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateForm")
   Err.Raise gErrhandler.LastErrNo, "ValidateForm", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
   
   ValidateDetail = False
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         If Not AccValidate_Lengh(txtEqMakeCode.Text, lblEqMake.Caption, txtEqMakeCode.maxLength, txtEqMakeCode.maxLength, True, True) Then
            mLock.UnlockUI
            If txtEqMakeCode.Enabled And txtEqMakeCode.Visible Then
               txtEqMakeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If txtEqMakeName.Text = "" Then
            Call MsgBox(GetMsg(Missing_Data, lblEqMake.Caption) _
                              , vbExclamation _
                              , MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEqMakeCode.Enabled And txtEqMakeCode.Visible Then
               txtEqMakeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtEqModelCode.Text, lblEqModel.Caption, 1, txtEqModelCode.maxLength, True, True) Then
            mLock.UnlockUI
            If txtEqModelCode.Enabled And txtEqModelCode.Visible Then
               txtEqModelCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If txtEqMakeName.Text = "" Then
            Call MsgBox(GetMsg(Missing_Data, lblEqModel.Caption) _
                              , vbExclamation _
                              , MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEqModelCode.Enabled And txtEqModelCode.Visible Then
               txtEqModelCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      
         If Not AccValidate_Number(txtPriceE.Text, lblPriceE.Caption, True, True) Then
            mLock.UnlockUI
            If txtPriceE.Enabled And txtPriceE.Visible Then
               txtPriceE.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      
      Case gAppType.App_Part_Type_P
         If Not AccValidate_Number(txtPriceP.Text, lblPriceP.Caption, True, True) Then
            mLock.UnlockUI
            If txtPriceP.Enabled And txtPriceP.Visible Then
               txtPriceP.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   End Select

   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Sub SetDocStatus()
On Error GoTo ErrHandle
   
   Dim blnDocStatusOK As Boolean
   Dim blnNoDocStatus As Boolean
   Dim blnReady As Boolean
   
   If FormMode = Ready Then blnReady = True
   
   If f128_data.GET_DOC_STATUS = "" Then
      blnNoDocStatus = True
   ElseIf f128_data.GET_DOC_STATUS = FLAG_Y Then
      blnDocStatusOK = True
   End If
   
   cmdEdit.Enabled = Not blnDocStatusOK And blnReady
   cmdDelete.Enabled = Not blnDocStatusOK And blnReady
   
   lblStatus.Caption = IIf(blnNoDocStatus, "", doc_status & _
                       IIf(blnDocStatusOK, DOC_STATUS_Y, DOC_STATUS_N))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "SetDocStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetSupplierByF101()
On Error GoTo ErrHandle
   
   Dim blnEnable As Boolean
   
   If f128_data.GET_F101_ID = "" Or _
      (f128_data.GET_F122_R_ID = "" And f128_data.GET_TENDER_R_ID = "") Then
      blnEnable = True
   End If
   
   txtSupplierCode.Locked = Not blnEnable
   cmdSupplier.Enabled = blnEnable
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSupplierByF101")
   Err.Raise gErrhandler.LastErrNo, "SetSupplierByF101", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex(frmUI As control, ByRef Index As Integer, Optional ByVal TabStop As Boolean = True)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is Frame And _
      Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT

   If Index < 0 Then GoTo BEFORE_EXIT

   frmUI.tabIndex = Index
   frmUI.TabStop = TabStop

   Index = Index + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextBoxProperty(txtUI As SmartTextBox, _
                               ByVal maxLength As Integer, _
                               ByVal inputStyle As eInputStyle, _
                               ByVal alignMent As AlignmentConstants, _
                               Optional ByVal maxVal As String = gConstFormat_16Digit)
On Error GoTo ErrHandle

   txtUI.maxLength = maxLength
   txtUI.inputStyle = inputStyle
   txtUI.alignMent = alignMent

   If inputStyle = eNumberOnly Or inputStyle = eNumberHasComma Then
      If maxVal = gConstFormat_16Digit Then maxVal = gConstFormat_14
      txtUI.MaxValue = CLng(maxVal)
   ElseIf inputStyle = eCurrency Or inputStyle = eFloating Then
      txtUI.MaxValue = CDbl(maxVal)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextBoxProperty")
   Err.Raise gErrhandler.LastErrNo, "SetTextBoxProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetCboConPeriod()
On Error GoTo ErrHandle

   Dim blnDate As Boolean
   
   If gCurrAppPartType <> gAppType.App_Part_Type_S Then GoTo BEFORE_EXIT
   
   Select Case cboConPeriod.ValueStr
      Case gExpectDate.Date
         blnDate = True
      
      Case Else
         mskConsignDateFr = gConstMskDate
         mskConsignDateTo = gConstMskDate
   End Select
   
   lblConsignDateFr.Visible = blnDate
   mskConsignDateFr.Visible = blnDate
   cmdConsignDateFr.Visible = blnDate
   
   lblConsignDateTo.Visible = blnDate
   mskConsignDateTo.Visible = blnDate
   cmdConsignDateTo.Visible = blnDate
   
   txtConPeriod.Visible = Not blnDate

   cboConPeriod.Left = IIf(blnDate, txtConPeriod.Left, mConPeriodLeft)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCboConPeriod")
   Err.Raise gErrhandler.LastErrNo, "SetCboConPeriod", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateDate()
On Error GoTo ErrHandle
   
   Dim DiffDay As Integer
   
   If Not AccValidate_Date(mskConsignDateFr.Text, lblConsignDateFr.Caption, _
                           True, False, False) Or _
      Not AccValidate_Date(mskConsignDateTo.Text, lblConsignDateTo.Caption, _
                           True, False, False) Then
                           
      txtConPeriod.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(mskConsignDateFr.Text, mskConsignDateTo.Text) < 0 Then
      txtConPeriod.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   DiffDay = CDate(mskConsignDateTo.Text) - CDate(mskConsignDateFr.Text) + 1
   If DiffDay < 1 Then DiffDay = 1
   
   txtConPeriod.Text = Format_Number(DiffDay, 0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateF141Amt")
   Err.Raise gErrhandler.LastErrNo, "CalculateF141Amt", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearUI
   
   FormMode = Add
   Call SetFormMode(FormMode)
   Call SetFrameSelect(MAIN_TAB)
   
   mLock.UnlockUI
   If txtF128.Visible And txtF128.Enabled Then
      txtF128.SetFocus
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   FormMode = edit
   Call SetFormMode(FormMode)
   Call SetSupplierByF101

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm) _
            , vbYesNo + vbQuestion + vbDefaultButton2 _
            , MSG_TITLE_QUESTION) _
            = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteF128() Then GoTo BEFORE_EXIT
   Call ClearUI
   
   FormMode = initial
   Call SetFormMode(FormMode)
   Call SetFrameSelect(MAIN_TAB)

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB08
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRepEMSFB08
   
   Call Load(frmPrev)
   
   clsRpt.SET_VSP = frmPrev.mSVSP
   clsRpt.SET_F128_ID = f128_data.GET_F128_ID
   
   If Not clsRpt.Preview Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPrev, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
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

Private Sub cmdGFMIS_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim mVSP As SVSP
   Dim frmPrint As frmEMSSB30
   
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB10

   Set frmPrint = New frmEMSSB30
   
   frmPrint.P_F128_ID = f128_data.GET_F128_ID
   
   Call frmPrint.Show(vbModal)

   If Not frmPrint.P_SELECTED Then GoTo BEFORE_EXIT

   Set frmPrev = New frmPreview
   
   frmPrev.mSVSP.SaveFile = frmPrint.P_SAVE_FILE
   
   If frmPrint.P_SAVE_FILE Then
      frmPrev.mSVSP.FileName = frmPrint.P_FILE_NAME
      Call frmPrev.mSVSP.OpenSaveFile
   End If

   Call Load(frmPrev)

   Set clsRpt = New clsRepEMSFB10
   
   clsRpt.SET_F128_ID = f128_data.GET_F128_ID
   clsRpt.SET_VSP = frmPrev.mSVSP
   
   If Not clsRpt.Preview Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPrev, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGFMIS_Click")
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
   
   If Not LstF128 Then GoTo BEFORE_EXIT
   If Not GetF128 Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   Call GetUI
   
   If Not SaveF128 Then GoTo BEFORE_EXIT
   If Not GetF128() Then GoTo BEFORE_EXIT
   Call AfterGetData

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearUI
   
   If FormMode <> edit Then
      FormMode = initial
      Call SetFormMode(FormMode)
      Call SetFrameSelect(MAIN_TAB)
      GoTo BEFORE_EXIT
   End If
   
   f128_data.SET_F128_NO = f128_data.GET_LAST_F128_NO
   If Not GetF128() Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub cmdExit_Click()
   Call Me.Hide
   RaiseEvent UnloadForm
   Call Unload(Me)
End Sub

Private Sub cboConPeriod_Click()
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not txtConPeriod.Visible And cboConPeriod.ValueStr <> gExpectDate.Date Then
      txtConPeriod.Text = ""
   End If
   
   Call SetCboConPeriod
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboConPeriod_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAuthName_Change()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If

    txtAuthPos.Text = ""

BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboAuthName_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cboAuthName_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
       Exit Sub
    End If

    txtAuthPos.Text = cboAuthName.Text2

BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboAuthName_Change")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
       MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub grdDataE_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdDataE.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call SetUI(GRID_SELECT)
   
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

Private Sub grdDataP_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdDataP.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call SetUI(GRID_SELECT)
   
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

Private Sub grdDataS_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdDataS.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call SetUI(GRID_SELECT)
   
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

Private Sub mskConsignDateFr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call CalculateDate
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskConsignDateFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskConsignDateTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call CalculateDate
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskConsignDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub tabMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call SetFrameSelect(Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f128_data.GET_F101_ID = "" Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEx.Rebind

   txtF101Date.Text = ""
   txtVatType.Text = ""
   txtVat.Text = ""
   txtRefDesc.Text = ""
   txtConPeriod.Text = ""
   cboConPeriod.TextClear
   f128_data.SET_F101_ID = ""
   f128_data.SET_SUPPLIER_ID = ""
   
   Call ClearUI(SUPPLIER)
   Call ClearUI(CONSIGN)
   Call ClearUI(GRID_SELECT)
   Call SetFormMode(FormMode)
   Call SetSupplierByF101
   Call SetCboConPeriod
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtF101No.Text, "อ้างอิง พ.1-01", 1, txtF101No.maxLength, True, False) Then
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetRefF101(txtF101No.Text) Then GoTo BEFORE_EXIT
   Call AfterGetRefData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetailE_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim currRow As Integer
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   currRow = grdDataE.row
   Call ModifyGridData
   grdDataE.row = currRow
   
   Call CalculateTotal
   Call SetUI(GRID_SELECT)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetailE_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetailP_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim currRow As Integer
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   currRow = grdDataP.row
   Call ModifyGridData
   grdDataP.row = currRow
   
   Call CalculateTotal
   Call SetUI(GRID_SELECT)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetailP_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetailS_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim currRow As Integer
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   currRow = grdDataS.row
   Call ModifyGridData
   grdDataS.row = currRow
   
   Call CalculateTotal
   Call SetUI(GRID_SELECT)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetailS_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqMakeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstEqMake Then GoTo BEFORE_EXIT
   Call SetUI(EQUIP)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqMakeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqModelCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not AccValidate_Lengh(txtEqMakeCode.Text, lblEqMake.Caption, txtEqMakeCode.maxLength, txtEqMakeCode.maxLength, True, False) Then
      mLock.UnlockUI
      If txtEqMakeCode.Enabled And txtEqMakeCode.Visible Then
         txtEqMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqMakeName.Text <> "" Then
      f128_data.SET_EQ_MAKE_CODE = txtEqMakeCode.Text
      f128_data.SET_EQ_MAKE_NAME = txtEqMakeName.Text
   Else
      If Not GetEqMake(txtEqMakeCode.Text) Then GoTo BEFORE_EXIT
      txtEqMakeName.Text = f128_data.GET_EQ_MAKE_NAME
   End If
   
   If Not LstEqModel Then GoTo BEFORE_EXIT
   Call SetUI(EQUIP)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqModelCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF101_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LstF101 Then GoTo BEFORE_EXIT
   If Not GetRefF101(f128_data.GET_F101_NO) Then GoTo BEFORE_EXIT
   Call AfterGetRefData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF101_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF128_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LstF128 Then GoTo BEFORE_EXIT
   If Not GetF128 Then GoTo BEFORE_EXIT
   Call AfterGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF128Date_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskF128)
   Call SetHighLightMaskEdBox(mskF128)
   mLock.UnlockUI
   mskF128.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF128Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConsignDateFr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskConsignDateFr)
   Call SetHighLightMaskEdBox(mskConsignDateFr)
   mLock.UnlockUI
   mskConsignDateFr.SetFocus
   
   Call CalculateDate

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF128Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConsignDateTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskConsignDateTo)
   Call SetHighLightMaskEdBox(mskConsignDateTo)
   mLock.UnlockUI
   mskConsignDateTo.SetFocus
   
   Call CalculateDate

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConsignDateTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstSupplier Then GoTo BEFORE_EXIT
   If Not GetSupplier(txtSupplierCode.Text) Then GoTo BEFORE_EXIT
   Call SetUI(SUPPLIER)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSupplier_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqMakeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtEqMakeName.Text = ""
   txtEqModelCode.Text = ""
   txtEqModelName.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtEqMakeCode.Text, lblEqMake.Caption, txtEqMakeCode.maxLength, txtEqMakeCode.maxLength, True, False) Then
      mLock.UnlockUI
      If txtEqMakeCode.Enabled And txtEqMakeCode.Visible Then
         txtEqMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEqMake(txtEqMakeCode.Text) Then GoTo BEFORE_EXIT
   
   f128_data.SET_EQ_MODEL_CODE = ""
   f128_data.SET_EQ_MODEL_NAME = ""
   
   Call SetUI(EQUIP)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqModelCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtEqModelName.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqModelCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqModelCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtEqMakeCode.Text, lblEqMake.Caption, txtEqMakeCode.maxLength, txtEqMakeCode.maxLength, True, False) Then
      mLock.UnlockUI
      If txtEqMakeCode.Enabled And txtEqMakeCode.Visible Then
         txtEqMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEqMake(txtEqMakeCode.Text) Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtEqModelCode.Text, lblEqModel.Caption, 1, txtEqModelCode.maxLength, True, False) Then
      mLock.UnlockUI
      If txtEqModelCode.Enabled And txtEqModelCode.Visible Then
         txtEqModelCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEqModel(txtEqMakeCode.Text, txtEqModelCode.Text) Then GoTo BEFORE_EXIT
   
   Call SetUI(EQUIP)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqModelCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   If f128_data.GET_F128_ID = "" Then GoTo BEFORE_EXIT
   Call ClearUI(ALL, True)
   Call SetCboConPeriod
   FormMode = initial
   Call SetFormMode(FormMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF128_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      mLock.UnlockUI
      If txtF128.Enabled And txtF128.Visible Then
         txtF128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF128.Text, lblF128.Caption, 1, txtF128.maxLength, True, False) Then
      mLock.UnlockUI
      If txtF128.Enabled And txtF128.Visible Then
         txtF128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   f128_data.SET_F128_NO = txtF128.Text
   If Not GetF128 Then GoTo BEFORE_EXIT
   Call AfterGetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF128_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPriceE_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If txtPriceP.Text <> "" And txtQuantityP.Text <> "" Then
      txtTotPriceP.Text = val(UnFormat_Number(txtPriceP.Text)) * val(UnFormat_Number(txtQuantityP.Text, 0))
   Else
      txtTotPriceP.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPriceE_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPriceP_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If txtPriceP.Text <> "" And txtQuantityP.Text <> "" Then
      txtTotPriceP.Text = val(UnFormat_Number(txtPriceP.Text)) * val(UnFormat_Number(txtQuantityP.Text, 0))
   Else
      txtTotPriceP.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPriceP_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPriceS_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtPriceS.Text <> "" And txtQuantityS.Text <> "" Then
      txtTotPriceS.Text = val(UnFormat_Number(txtPriceS.Text)) * val(UnFormat_Number(txtQuantityS.Text, 0))
   Else
      txtTotPriceS.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPriceS_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f128_data.GET_SUPPLIER_ID = "" Then GoTo BEFORE_EXIT
   txtSupplierName.Text = ""
   txtSupplierAddr.Text = ""
   f128_data.SET_SUPPLIER_ID = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplier_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtSupplierCode.Text, lblSupplier.Caption, 1, txtSupplierCode.maxLength, True, False) Then
      mLock.UnlockUI
      If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetSupplier(txtSupplierCode.Text) Then GoTo BEFORE_EXIT
   Call SetUI(SUPPLIER)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
