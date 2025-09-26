VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSD01 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7590
   ClientLeft      =   -105
   ClientTop       =   1395
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7590
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6660
      Left            =   0
      TabIndex        =   36
      Top             =   0
      Width           =   11550
      Begin VB.CommandButton cmdCalen 
         Height          =   345
         Left            =   11025
         Picture         =   "frmEMSSD01.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   5025
         Width           =   375
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   47
         Top             =   6240
         Width           =   11310
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3660
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   0
            Width           =   1680
            _ExtentX        =   2963
            _ExtentY        =   556
            BackColor       =   14737632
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
            Left            =   9375
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   0
            Width           =   1680
            _ExtentX        =   2963
            _ExtentY        =   556
            BackColor       =   14737632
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
            Left            =   780
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   0
            Width           =   1680
            _ExtentX        =   2963
            _ExtentY        =   556
            BackColor       =   14737632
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
            Left            =   6405
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   0
            Width           =   1680
            _ExtentX        =   2963
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8420
            TabIndex        =   51
            Top             =   45
            Width           =   885
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5660
            TabIndex        =   50
            Top             =   45
            Width           =   675
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   49
            Top             =   45
            Width           =   480
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2940
            TabIndex        =   48
            Top             =   45
            Width           =   690
         End
      End
      Begin VB.Frame fraDetailDatas 
         BackColor       =   &H00C0E0FF&
         Height          =   4335
         Left            =   90
         TabIndex        =   40
         Top             =   690
         Width           =   11355
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10005
            TabIndex        =   7
            Top             =   2820
            Width           =   1215
         End
         Begin VB.CommandButton cmdGetOffEquip 
            Caption         =   "ดึงข้อมูลตรวจสอบครุภัณฑ์สำนักงานประจำปี"
            Height          =   360
            Left            =   150
            TabIndex        =   4
            Top             =   2340
            Width           =   3750
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   2115
            Left            =   135
            TabIndex        =   3
            Top             =   210
            Width           =   11085
            _ExtentX        =   19553
            _ExtentY        =   3731
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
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
            FormatStyle(1)  =   "frmEMSSD01.frx":0700
            FormatStyle(2)  =   "frmEMSSD01.frx":085C
            FormatStyle(3)  =   "frmEMSSD01.frx":090C
            FormatStyle(4)  =   "frmEMSSD01.frx":09C0
            FormatStyle(5)  =   "frmEMSSD01.frx":0A98
            FormatStyle(6)  =   "frmEMSSD01.frx":0B50
            ImageCount      =   0
            PrinterProperties=   "frmEMSSD01.frx":0C30
         End
         Begin EMS.SmartTextBox txtOffEqTypeName 
            Height          =   315
            Left            =   2550
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   2820
            Width           =   2595
            _ExtentX        =   4577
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
         Begin EMS.SmartTextBox txtUnitPrice 
            Height          =   315
            Left            =   3930
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   3540
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   -2147483643
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1500
            TabIndex        =   14
            Top             =   3900
            Width           =   7515
            _ExtentX        =   13256
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
            DisableBorderColor=   14737632
         End
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   1500
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   3540
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   4210752
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   6
            MaxValue        =   999999999
            MaxLength       =   11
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
         Begin EMS.SmartTextBox txtTotalPrice 
            Height          =   315
            Left            =   7140
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   3540
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOffEqTypeCode 
            Height          =   315
            Left            =   1500
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   2820
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtOffEqCode 
            Height          =   315
            Left            =   6090
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   2820
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtOffEqName 
            Height          =   315
            Left            =   7140
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   2820
            Width           =   2595
            _ExtentX        =   4577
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
         Begin EMS.SmartTextBox txtOffEqNo 
            Height          =   315
            Left            =   1500
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   3180
            Width           =   3660
            _ExtentX        =   6456
            _ExtentY        =   556
            BackColor       =   -2147483643
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   6090
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   3180
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   7140
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   3180
            Width           =   2595
            _ExtentX        =   4577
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
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            Height          =   195
            Left            =   5715
            TabIndex        =   63
            Top             =   3180
            Width           =   300
         End
         Begin VB.Label lblPartNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   210
            TabIndex        =   60
            Top             =   3180
            Width           =   1200
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   300
            TabIndex        =   46
            Top             =   2820
            Width           =   1110
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อหน่วย "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2850
            TabIndex        =   45
            Top             =   3540
            Width           =   1005
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   44
            Top             =   3900
            Width           =   720
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   915
            TabIndex        =   43
            Top             =   3540
            Width           =   540
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคารวม "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6405
            TabIndex        =   42
            Top             =   3540
            Width           =   675
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5265
            TabIndex        =   41
            Top             =   2820
            Width           =   750
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   840
         Left            =   45
         TabIndex        =   37
         Top             =   120
         Width           =   11445
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   11010
            TabIndex        =   1
            Top             =   100
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   8805
            TabIndex        =   0
            Top             =   100
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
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
            DisableBorderColor=   14737632
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   5070
            TabIndex        =   2
            Top             =   100
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
            DisableBorderColor=   14737632
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3705
            TabIndex        =   39
            Top             =   160
            Width           =   1350
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึกข้อความ จน.5 "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   6945
            TabIndex        =   38
            Top             =   160
            Width           =   1785
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   285
         Left            =   9735
         TabIndex        =   15
         Top             =   5055
         Width           =   1230
         _ExtentX        =   2170
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPosition1 
         Height          =   315
         Left            =   1950
         TabIndex        =   20
         Top             =   5820
         Width           =   2445
         _ExtentX        =   4313
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtPosition2 
         Height          =   315
         Left            =   5460
         TabIndex        =   21
         Top             =   5820
         Width           =   2445
         _ExtentX        =   4313
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtPosition3 
         Height          =   315
         Left            =   8925
         TabIndex        =   22
         Top             =   5820
         Width           =   2445
         _ExtentX        =   4313
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.ComboSelect cboCommitee3 
         Height          =   315
         Left            =   8925
         TabIndex        =   19
         Top             =   5430
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.ComboSelect cboCommitee2 
         Height          =   315
         Left            =   5460
         TabIndex        =   18
         Top             =   5430
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.ComboSelect cboCommitee1 
         Height          =   315
         Left            =   1950
         TabIndex        =   17
         Top             =   5430
         Width           =   2505
         _ExtentX        =   4419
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
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8955
         TabIndex        =   59
         Top             =   5100
         Width           =   735
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประธานคณะกรรมการ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   300
         TabIndex        =   58
         Top             =   5310
         Width           =   1530
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตรวจสอบพัสดุประจำปี "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   330
         TabIndex        =   57
         Top             =   5520
         Width           =   1560
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4695
         TabIndex        =   56
         Top             =   5490
         Width           =   705
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8190
         TabIndex        =   55
         Top             =   5490
         Width           =   705
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1275
         TabIndex        =   54
         Top             =   5820
         Width           =   645
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8235
         TabIndex        =   53
         Top             =   5820
         Width           =   645
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4755
         TabIndex        =   52
         Top             =   5820
         Width           =   645
      End
   End
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   0
      TabIndex        =   35
      Top             =   6645
      Width           =   11535
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   5910
         TabIndex        =   31
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4440
         TabIndex        =   30
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10140
         TabIndex        =   33
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8700
         TabIndex        =   32
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2940
         TabIndex        =   29
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1500
         TabIndex        =   28
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   60
         TabIndex        =   27
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10140
         TabIndex        =   34
         Top             =   45
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSSD01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD01"
Private Const SCREEN_ID_OFFICE = "EMSSD01"
Private Const SCREEN_ID_SURVEY = "EMSSD16"
Private Const TITLE_NAME = "บัญชีครุภัณฑ์{ProductType} ที่ควรจำหน่าย (จน.5)"
Private Const BTN_GET_EQ = "ดึงข้อมูลตรวจสอบครุภัณฑ์{ProductType}ประจำปี"
Private Const KEY_PRODUCT_TYPE = "{ProductType}"

Private Enum GCOL
   C_ORDER_NO = 0 ' ลำดับ
   
   C_OFF_EQ_TYPE_NAME
   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   
   C_OFF_EQ_NO
   
   C_QUANTITY_D
   C_UNIT_PRICE_D
   C_TOTAL_D
   
   C_JN5_REMARK
   
   '----- Hidden Field
   C_OFF_EQ_TYPE_CODE
   C_ASSET_OFF_EQ_CODE

   C_OFF_EQ_MAKE_CODE
   
   C_JN5_D_ID
   C_OFF_EQ_ID
   C_SURVEY_ID
   C_FLAG_DISPOSAL
   C_OFF_EQ_MAKE_ID
   C_FLAG_APPROVE
   C_UNIT_SHORT_NAME

   C_OFF_EQ_SERIAL_NO
   C_ASSET_OFF_EQ_ID
   
   C_OFF_EQ_MODEL
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_TYPE_ID
   C_UNIT_ID
   
   C_PRICE ' A4_GetOffEqAudit
   
   C_QUANTITY
   C_UNIT_PRICE
   C_TOTAL

   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private rpt As clsReport
Private mErrCode As Long

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode
Private mServiceName As String

Private mJN5_ID As String
Private mJN5IntDocNo As String
Private mYearlyFlag As String
Private mOffEqAuditID As String
Private mSurveyAuditID As String

'Main Screen Input
Private sBudgetYear As String
Private sDocDate As String
Private sCmittName1 As String
Private sCmittName2 As String
Private sCmittName3 As String
Private sCmittPos1 As String
Private sCmittPos2 As String
Private sCmittPos3 As String

Public Event UnloadForm()

Private mObjectCode As String
Private mProductType As String
Private mScreenID  As String
Private mTitleName As String

Public Property Let ObjectCode(pValue As String)
   mObjectCode = pValue
End Property

Public Property Let ProductType(pValue As String)
   mProductType = pValue
End Property

Private Sub LoadScreenInput()
On Error GoTo ErrHandle

   mJN5IntDocNo = Trim$(txtDocNo.Text)
   sDocDate = DateDMY2YMD(mskDate.Text)
   
   sBudgetYear = txtBudgetYear.Text
   
   sCmittName1 = Trim$(cboCommitee1.Text)
   sCmittPos1 = Trim$(txtPosition1.Text)
   
   sCmittName2 = Trim$(cboCommitee2.Text)
   sCmittPos2 = Trim$(txtPosition2.Text)
   
   sCmittName3 = Trim$(cboCommitee3.Text)
   sCmittPos3 = Trim$(txtPosition3.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadScreenInput")
   Err.Raise gErrhandler.LastErrNo, "LoadScreenInput", gErrhandler.LastErrMsg
End Sub

'--------------------------------------------
' SERVICE CALLER
'--------------------------------------------

Private Function BindGridData(gSaSc As SASc_5, lngSout As Long, Optional bGetJN5 As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim lngRowcount As Long
Dim pData() As String
Dim cpd As clsPipeData

Dim lngI As Long
Dim tmpQuaitiy As String
Dim tmpPrice As String

   BindGridData = False
   
   Call mCArray.Clear
   
   lngRowcount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   If lngRowcount = 0 Then GoTo BEFORE_EXIT
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cpd = New clsPipeData
   
   With cpd
   
      If Not .init(gSaSc, ColumnPipe, lngRowcount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      If mProductType = PRODUCT_TYPE_SURVEY Then
         Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "SURVEY_TYPE_CODE")
         Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "SURVEY_TYPE_NAME")
         Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "MAKE_CODE")
         Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "MAKE_NAME")
         Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_SURVEY_CODE")
         Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_SURVEY_NAME")
         Call .SetValue(GCOL.C_SURVEY_ID, "SURVEY_ID")
         Call .SetValue(GCOL.C_OFF_EQ_NO, "SURVEY_NO")
         
      Else
         Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
         Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
         Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
         Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
         Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
         Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
         Call .SetValue(GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
         Call .SetValue(GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
         
      End If
      
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_PRICE, "PRICE")
   
      If bGetJN5 Then
      
         Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
         Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
         Call .SetValue(GCOL.C_TOTAL, "TOTAL")
         Call .SetValue(GCOL.C_JN5_REMARK, "JN5_REMARK")
         Call .SetValue(GCOL.C_JN5_D_ID, "JN5_D_ID")
         
         Call .SetValue(GCOL.C_FLAG_DISPOSAL, "FLAG_DISPOSAL")
         Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
         Call .SetValue(GCOL.C_FLAG_APPROVE, "FLAG_APPROVE")
         Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
         Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
         Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
         Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
         Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
         Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
      
      End If
      
      For lngI = 1 To lngRowcount
         
         pData(GCOL.C_ORDER_NO) = lngI
         pData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
         pData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
         
         pData(GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
         pData(GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(GCOL.C_OFF_EQ_MAKE_NAME)
         
         pData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
         pData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
         
         pData(GCOL.C_OFF_EQ_NO) = .GetValue(GCOL.C_OFF_EQ_NO)
         
         pData(GCOL.C_OFF_EQ_ID) = .GetValue(GCOL.C_OFF_EQ_ID)
         pData(GCOL.C_SURVEY_ID) = .GetValue(GCOL.C_SURVEY_ID)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)

         If bGetJN5 Then
         
            tmpQuaitiy = .GetValue(GCOL.C_QUANTITY)
            tmpPrice = .GetValue(GCOL.C_UNIT_PRICE)

            pData(GCOL.C_JN5_REMARK) = .GetValue(GCOL.C_JN5_REMARK)
            pData(GCOL.C_JN5_D_ID) = .GetValue(GCOL.C_JN5_D_ID)
            
            pData(GCOL.C_FLAG_DISPOSAL) = .GetValue(GCOL.C_FLAG_DISPOSAL)
            
            pData(GCOL.C_FLAG_APPROVE) = .GetValue(GCOL.C_FLAG_APPROVE)
            pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
            
            pData(GCOL.C_OFF_EQ_MODEL) = .GetValue(GCOL.C_OFF_EQ_MODEL)
            pData(GCOL.C_OFF_EQ_PROPERTY) = .GetValue(GCOL.C_OFF_EQ_PROPERTY)
            
            pData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
            pData(GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(GCOL.C_OFF_EQ_MAKE_ID)
            pData(GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(GCOL.C_OFF_EQ_SERIAL_NO)
            pData(GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(GCOL.C_OFF_EQ_TYPE_ID)
            
         Else
         
            tmpPrice = .GetValue(GCOL.C_PRICE)
            tmpQuaitiy = 1

         End If

         'Internal Data
         pData(GCOL.C_QUANTITY) = tmpQuaitiy
         pData(GCOL.C_UNIT_PRICE) = tmpPrice
         pData(GCOL.C_TOTAL) = CStr(val(tmpQuaitiy) * val(tmpPrice))
         
         'Display Data
         pData(GCOL.C_QUANTITY_D) = Format_Number(pData(GCOL.C_QUANTITY), 0)
         pData(GCOL.C_UNIT_PRICE_D) = Format_Number(pData(GCOL.C_UNIT_PRICE))
         pData(GCOL.C_TOTAL_D) = Format_Number(pData(GCOL.C_TOTAL))
            
         mCArray.Add pData
         
      Next lngI
      
   End With
   
   BindGridData = True
   
BEFORE_EXIT:
   If Not cpd Is Nothing Then Set cpd = Nothing
   Exit Function
ErrHandle:
   If Not cpd Is Nothing Then Set cpd = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "BindGridData")
   Err.Raise gErrhandler.LastErrNo, "BindGridData", gErrhandler.LastErrMsg
End Function

Private Function GetOfficeEquipAudit() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   GetOfficeEquipAudit = False
   
   sServiceName = "A4_GetOffEqAudit"
   
   '- Screen Input Var
   Dim sBudgetYear As String: sBudgetYear = val(Trim$(txtBudgetYear.Text) - 1)

   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "D") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", "C") Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mOffEqAuditID = SASDGetValue(gSaSc, lngSout, "OFF_EQ_AUDIT_ID")
   
   If BindGridData(gSaSc, lngSout, False) Then
      mCGridEx.Rebind
   End If
   
   GetOfficeEquipAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOfficeEquipAudit")
   Err.Raise gErrhandler.LastErrNo, "GetOfficeEquipAudit", gErrhandler.LastErrMsg
End Function

Private Function GetSurveyAudit() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   GetSurveyAudit = False
   
   sServiceName = "A4_GetSurveyAudit"
   
   '- Screen Input Var
   Dim sBudgetYear As String: sBudgetYear = val(Trim$(txtBudgetYear.Text) - 1)

   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DIS_FLAG", FLAG_Y) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mSurveyAuditID = SASDGetValue(gSaSc, lngSout, "SURVEY_AUDIT_ID")
   
   If BindGridData(gSaSc, lngSout, False) Then
      mCGridEx.Rebind
   End If
   
   GetSurveyAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetSurveyAudit")
   Err.Raise gErrhandler.LastErrNo, "GetSurveyAudit", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim tmpDate As String

   LoadData = False

   ' Call Service Staff -----------------------

   sServiceName = "E13_GetJN5"

   ' Screen Input var -----
   Dim sJN5_DocNo As String: sJN5_DocNo = Trim$(txtDocNo.Text)
   
   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   
   If mJN5_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   ElseIf mJN5IntDocNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mJN5IntDocNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding bug mJN5_ID && mJN5IntDocNo are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mJN5_ID = SASDGetValue(gSaSc, lngSout, "JN5_ID")
   mJN5IntDocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   txtDocNo.Text = mJN5IntDocNo
   mYearlyFlag = SASDGetValue(gSaSc, lngSout, "FLAG_YEARLY")
   mOffEqAuditID = SASDGetValue(gSaSc, lngSout, "OFF_EQ_AUDIT_ID")
   mSurveyAuditID = SASDGetValue(gSaSc, lngSout, "SURVEY_AUDIT_ID")
   
   tmpDate = SASDGetValue(gSaSc, lngSout, "DOC_DATE")
   If tmpDate <> "" Then
      mskDate.Text = ThaiDate(tmpDate)
   End If
   
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   
   cboCommitee1.Text = SASDGetValue(gSaSc, lngSout, "JN5_COMMITTEE_NAME1")
   txtPosition1.Text = SASDGetValue(gSaSc, lngSout, "JN5_POSITION1")
   cboCommitee2.Text = SASDGetValue(gSaSc, lngSout, "JN5_COMMITTEE_NAME2")
   txtPosition2.Text = SASDGetValue(gSaSc, lngSout, "JN5_POSITION2")
   cboCommitee3.Text = SASDGetValue(gSaSc, lngSout, "JN5_COMMITTEE_NAME3")
   txtPosition3.Text = SASDGetValue(gSaSc, lngSout, "JN5_POSITION3")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "JN5_CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN5_CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "JN5_UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN5_UPDATE_DATETIME"))

   If BindGridData(gSaSc, lngSout) Then
      mCGridEx.Rebind
   End If
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SASDAddCommonVars(gSaSc As SASc_5, lngSin As Long) As Boolean
On Error GoTo ErrHandle

   SASDAddCommonVars = False

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mJN5IntDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", sDocDate) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   
   ' For Not (2013-04-25) Only "Y" Accepted -- Yearly
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_YEARLY", "Y") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_AUDIT_ID", mOffEqAuditID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_AUDIT_ID", mSurveyAuditID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "JN5_COMMITTEE_NAME1", sCmittName1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN5_POSITION1", sCmittPos1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN5_COMMITTEE_NAME2", sCmittName2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN5_POSITION2", sCmittPos2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN5_COMMITTEE_NAME3", sCmittName3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN5_POSITION3", sCmittPos3) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVarPipe(gSaSc, lngSin, "OFF_EQ_ID", mCArray, GCOL.C_OFF_EQ_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "SURVEY_ID", mCArray, GCOL.C_SURVEY_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "UNIT_ID", mCArray, GCOL.C_UNIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "UNIT_PRICE", mCArray, GCOL.C_UNIT_PRICE) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "QUANTITY", mCArray, GCOL.C_QUANTITY) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "JN5_REMARK", mCArray, GCOL.C_JN5_REMARK) Then GoTo BEFORE_EXIT

   SASDAddCommonVars = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SASDAddCommonVars")
   Err.Raise gErrhandler.LastErrNo, "SASDAddCommonVars", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

   InsertData = False

   ' Screen Input Var
   Call LoadScreenInput
   
   ' Call Service Staff ----------------------
   
   sServiceName = "E13_InsJN5"
   
   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   ' Returned Value
   mJN5_ID = SASDGetValue(gSaSc, lngSout, "JN5_ID")
   
   InsertData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

   UpdateData = False

   ' Prepair Condition
   Call LoadScreenInput

   ' Call Service Staff ----------------------
   sServiceName = "E13_UpdJN5"
   
   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "JN5_D_ID", mCArray, GCOL.C_JN5_D_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

   DeleteData = False

   ' Call Service Staff ----------------------
   sServiceName = "E13_DelJN5"
   
   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   DeleteData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

'--------------------------------------------
' END SERVICE CALLER
'--------------------------------------------

Private Function CheckDataInGrid() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long

   CheckDataInGrid = False

   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "ครุภัณฑ์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdEX.enabled Then grdEX.SetFocus
      GoTo BEFORE_EXIT
   End If

   CheckDataInGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function

Private Function CheckYear() As Boolean
   On Error GoTo ErrHandle

   CheckYear = False

   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประจำปีงบประมาณก่อน", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Year(txtBudgetYear, True) Then
         mLock.UnlockUI
         txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   CheckYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckYear")
   Err.Raise gErrhandler.LastErrNo, "CheckYear", gErrhandler.LastErrMsg
End Function

Private Sub ClearDetailData()
   On Error GoTo ErrHandle
   
   txtOffEqTypeCode.Text = ""
   txtOffEqTypeName.Text = ""
   
   txtOffEqCode.Text = ""
   txtOffEqName.Text = ""
   
   txtOffEqNo.Text = ""
   
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   
   txtQuantity.Text = ""
   txtUnitPrice.Text = ""
   txtTotalPrice.Text = ""
   
   txtRemark.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailData")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(bClearID As Boolean, Optional bClearDocNo As Boolean = False)
On Error GoTo ErrHandle

   If bClearID Then
      mJN5_ID = ""
   End If

   If bClearDocNo Then
      txtDocNo.Text = ""
   End If
   
   mJN5IntDocNo = ""
   txtBudgetYear.Text = ""
   
   mskDate.Text = gConstMskDate
   
   cboCommitee1.Text = ""
   txtPosition1.Text = ""
   cboCommitee2.Text = ""
   txtPosition2.Text = ""
   cboCommitee3.Text = ""
   txtPosition3.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   
   Call ClearDetailData
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Sub InitScreenInfo()
On Error GoTo ErrHandle

   If mProductType = PRODUCT_TYPE_SURVEY Then
      mScreenID = SCREEN_ID_SURVEY
      mTitleName = Replace(TITLE_NAME, KEY_PRODUCT_TYPE, PRODUCT_TYPE_SURVEY_DESC)
      cmdGetOffEquip.Caption = Replace(BTN_GET_EQ, KEY_PRODUCT_TYPE, PRODUCT_TYPE_SURVEY_DESC)
   Else
      mScreenID = SCREEN_ID_OFFICE
      mTitleName = Replace(TITLE_NAME, KEY_PRODUCT_TYPE, PRODUCT_TYPE_OFFICE_DESC)
      cmdGetOffEquip.Caption = Replace(BTN_GET_EQ, KEY_PRODUCT_TYPE, PRODUCT_TYPE_OFFICE_DESC)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitScreenInfo")
   Err.Raise gErrhandler.LastErrNo, "InitScreenInfo", gErrhandler.LastErrMsg
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   
   Me.tag = mScreenID & "-" & gCurrBudgetEquipType
   
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdPrint.tag = gE8_CMD_PRINT
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind.tag = gE8_CMD_SERACH
   
   Call SetTagPermission(Me, , True)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub FillDetails()
   On Error GoTo ErrHandle
   Dim sMachine As String, sMachineID As String
   Dim lngGRow As Long
   
   lngGRow = grdEX.RowIndex(grdEX.Row)

   Call ClearDetailData
   If mCArray.ItemCount > 0 Then
   
      txtOffEqTypeCode.Text = Trim$(mCArray.data(lngGRow, GCOL.C_OFF_EQ_TYPE_CODE))
      txtOffEqTypeName.Text = Trim$(mCArray.data(lngGRow, GCOL.C_OFF_EQ_TYPE_NAME))
      
      txtOffEqCode.Text = Trim$(mCArray.data(lngGRow, GCOL.C_ASSET_OFF_EQ_CODE))
      txtOffEqName.Text = Trim$(mCArray.data(lngGRow, GCOL.C_ASSET_OFF_EQ_NAME))
      
      txtOffEqNo.Text = Trim$(mCArray.data(lngGRow, GCOL.C_OFF_EQ_NO))
      
      txtMakeCode.Text = Trim$(mCArray.data(lngGRow, GCOL.C_OFF_EQ_MAKE_CODE))
      txtMakeName.Text = Trim$(mCArray.data(lngGRow, GCOL.C_OFF_EQ_MAKE_NAME))
      
      txtQuantity.Text = Trim$(mCArray.data(lngGRow, GCOL.C_QUANTITY_D))
      txtUnitPrice.Text = Trim$(mCArray.data(lngGRow, GCOL.C_UNIT_PRICE_D))
      txtTotalPrice.Text = Trim$(mCArray.data(lngGRow, GCOL.C_TOTAL_D))
      
      txtRemark.Text = Trim$(mCArray.data(lngGRow, GCOL.C_JN5_REMARK))
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetails")
   Err.Raise gErrhandler.LastErrNo, "FillDetails", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdEX, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทครุภัณฑ์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 3, jgexAlignLeft)
    
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)

   m_TotalWidth = 16

   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdEX, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function Validate_FlagApprove() As Boolean
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To mCArray.ItemCount
      If mCArray(i, GCOL.C_FLAG_APPROVE) = FLAG_Y Then
         Validate_FlagApprove = False
      End If
   Next i
   
   Validate_FlagApprove = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_FlagApprove")
   Err.Raise gErrhandler.LastErrNo, "Validate_FlagApprove", gErrhandler.LastErrMsg
End Function

Private Sub SetDetailMode(detailMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case detailMode
      Case Initial
         cmdEditDetail.enabled = False
         txtRemark.Locked = True
      
      Case Ready
         cmdEditDetail.enabled = True
         txtRemark.Locked = False
   
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnabledCommittee(bEnabled As Boolean)
On Error GoTo ErrHandle

   cboCommitee1.enabled = bEnabled
   cboCommitee2.enabled = bEnabled
   cboCommitee3.enabled = bEnabled
   
   txtPosition1.Locked = Not bEnabled
   txtPosition2.Locked = Not bEnabled
   txtPosition3.Locked = Not bEnabled
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabledCommittee")
   Err.Raise gErrhandler.LastErrNo, "SetEnabledCommittee", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ByVal enScrMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim ctrl As control
   
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdFind.enabled = cBoolTag(cmdFind.tag)
      
         mskDate.enabled = False
         cmdCalen.enabled = False
      
         txtBudgetYear.Locked = True
         
         grdEX.enabled = False
         cmdGetOffEquip.enabled = False
      
         Call SetEnabledCommittee(False)
      
      Case Enum_ScrMode.Ready
         cmdFind.enabled = cBoolTag(cmdFind.tag)
      
         mskDate.enabled = False
         cmdCalen.enabled = False
         
         txtBudgetYear.Locked = True
         
         grdEX.enabled = True
         cmdGetOffEquip.enabled = False
      
         Call SetEnabledCommittee(False)
      
      Case Enum_ScrMode.Add
         cmdFind.enabled = False
      
         mskDate.enabled = True
         cmdCalen.enabled = True
         
         txtBudgetYear.Locked = False
         
         grdEX.enabled = True
         cmdGetOffEquip.enabled = True
      
         Call SetEnabledCommittee(True)
      
      Case Enum_ScrMode.Edit
         cmdFind.enabled = False
      
         mskDate.enabled = True
         cmdCalen.enabled = True
      
         txtBudgetYear.Locked = True
         
         grdEX.enabled = True
         cmdGetOffEquip.enabled = False
      
         Call SetEnabledCommittee(True)
      
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpJN5()
On Error GoTo ErrHandle

   Dim frmSearch As frmEMSSD01s
   Set frmSearch = New frmEMSSD01s
   
   frmSearch.PRODUCT_TYPE = mProductType
   Call frmSearch.show(vbModal)
   If Not frmSearch.gDialogResult = vbOK Then GoTo BEFORE_EXIT
   
   mJN5_ID = frmSearch.JN5_ID
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   Call FillDetails
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If
   
BEFORE_EXIT:
   Unload frmSearch
   Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Unload frmSearch
   Set frmSearch = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopupJN5")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
   On Error GoTo ErrHandle

   Validate_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Function Validate_DocNo() As Boolean
On Error GoTo ErrHandle

Validate_DocNo = False

   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

Validate_DocNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   Validate_Master = False

   If Not Validate_DocNo Then GoTo BEFORE_EXIT
  
   If iMode = Add Then
      If Not Validate_Year(txtBudgetYear, True) Then
         mLock.UnlockUI
         txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CheckDataInGrid Then
      If txtBudgetYear.Text <> "" Then
         mLock.UnlockUI
         If cmdGetOffEquip.Visible And cmdGetOffEquip.enabled Then
            cmdGetOffEquip.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate.Text, True, , "วันที่จัดทำ", True) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Not Validate_Date_InBudgetYear(mskDate.Text, txtBudgetYear.Text) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
  
   'Validate ComboSelect ----------------------------
   If Trim$(cboCommitee1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการตรวจสอบพัสดุประจำปี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboCommitee1.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการตรวจสอบพัสดุประจำปี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPosition1.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitee2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboCommitee2.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPosition2.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitee3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboCommitee3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitee1.Text) = Trim$(cboCommitee2.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการและกรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboCommitee2.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitee1.Text) = Trim$(cboCommitee3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการและกรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboCommitee3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommitee2.Text) = Trim$(cboCommitee3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboCommitee2.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPosition3.SetFocus
      GoTo BEFORE_EXIT
   End If

   Call cls.AddCombo(cboCommitee1)
   Call cls.AddCombo(cboCommitee2)
   Call cls.AddCombo(cboCommitee3)
   If Not cls.Validate Then
      Validate_Master = False
      GoTo BEFORE_EXIT
   End If

   Validate_Master = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Sub cmdGetOffEquip_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not CheckYear Then GoTo BEFORE_EXIT
   
   If mProductType = PRODUCT_TYPE_SURVEY Then
      If Not GetSurveyAudit Then GoTo BEFORE_EXIT
   Else
      If Not GetOfficeEquipAudit Then GoTo BEFORE_EXIT
   End If
   
   dMode = Ready
   Call SetDetailMode(dMode)
   
   Call FillDetails
   
   cmdGetOffEquip.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGetOffEquip_Click")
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
   
   frmMain.lblScreenName.Caption = mTitleName
   frmMain.cStatusBar1.FormNo = mScreenID
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   iMode = Initial
   dMode = Initial
   
   Call InitScreenInfo
   
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   
   cboCommitee1.Clone = gCboOfficer
   cboCommitee2.Clone = gCboOfficer
   cboCommitee3.Clone = gCboOfficer
   
   cboCommitee1.LockLevel = cbsOffice
   cboCommitee2.LockLevel = cbsOffice
   cboCommitee3.LockLevel = cbsOffice
   
   fraDetailDatas.BackColor = COLOR_TAB_PANEL
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
      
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
   
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSSD01 Is Nothing Then Set frmEMSSD01 = Nothing
   
   RaiseEvent UnloadForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommitee1_Change()
On Error GoTo ErrHandle
   txtPosition1.Text = cboCommitee1.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitee1_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitee1_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitee1_Click()
On Error GoTo ErrHandle
   txtPosition1.Text = cboCommitee1.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitee1_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitee1_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitee2_Change()
On Error GoTo ErrHandle
   txtPosition2.Text = cboCommitee2.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitee2_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitee2_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitee2_Click()
On Error GoTo ErrHandle
   txtPosition2.Text = cboCommitee2.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitee2_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitee2_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitee3_Change()
On Error GoTo ErrHandle
   txtPosition3.Text = cboCommitee3.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitee3_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitee3_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitee3_Click()
On Error GoTo ErrHandle
   txtPosition3.Text = cboCommitee3.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitee3_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitee3_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   iMode = Add
   dMode = Initial
   
   mJN5_ID = ""
   
   Call ClearScreen(True, True)
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   
   If txtDocNo.Visible And txtDocNo.enabled Then txtDocNo.SetFocus
   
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

Private Sub cmdCalen_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)
   mLock.UnlockUI
   If mskDate.enabled Then mskDate.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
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
   
   If iMode = Add Then
      
      iMode = Initial
      Call ClearScreen(True, True)
      
   ElseIf iMode = Edit Then
      iMode = Ready
      txtDocNo.Text = mJN5IntDocNo
      
      If Not LoadData Then GoTo BEFORE_EXIT
      
      Call FillDetails
      
   End If
      
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(Initial)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then txtDocNo.SetFocus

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate_FlagApprove Then
      Call GetResMsg(0, "ไม่สามารถลบได้ เนื่องจากอนุมัติไปแล้ว", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, mTitleName), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) _
      = vbNo Then GoTo BEFORE_EXIT
      
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   iMode = Initial
   dMode = Initial
   
   Call ClearScreen(True, True)
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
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

Private Sub cmdEditDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim lngGRow As Long


   If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
   
   lngGRow = grdEX.RowIndex(grdEX.Row)
   
   If mCArray.ItemCount > 0 Then
      mCArray(lngGRow, GCOL.C_JN5_REMARK) = Trim$(txtRemark.Text)
   End If
   
   Call mCGridEx.RefreshRowIndex(lngGRow)
   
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

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate_FlagApprove Then
      Call GetResMsg(0, "ไม่สามารถแก้ไขได้ เนื่องจากอนุมัติไปแล้ว", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   
   iMode = Edit
   dMode = Ready
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

   Call FillDetails
   
   mJN5IntDocNo = Trim$(txtDocNo.Text)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If
   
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
   
   Unload Me
   RaiseEvent UnloadForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ShowPopUpJN5
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim errcode As Long
   Dim mClsReport As clsReport
   Dim sDateTime As String
   Dim sOrg_name As String

   sDateTime = GetServerUserDate

   sOrg_name = "ศูนย์เครื่องจักรกล " & gUser.Org_Name & " " & gUser.Parent_Org_Name
   sOrg_name = sOrg_name & " รหัส " & gUser.Org_Code & "-" & gUser.Org_SubCode

   Set mClsReport = New ClsRptEMSFD01
   '************** load form preview *******************
   Load frmPreview
   Set mClsReport.CGridArray = mCArray
   Set mClsReport.VSPrinter = frmPreview.mSVSP

   Call mClsReport.AddParam(sDateTime, "datetime")
   Call mClsReport.AddParam(sOrg_name, "org_name")
   Call mClsReport.AddParam(Trim$(txtDocNo.Text), "doc_no")
   Call mClsReport.AddParam(mskDate.Text, "DOC_DATE")

   Call mClsReport.AddParam(Trim$(cboCommitee1.Text), "COMMITTE_1")
   Call mClsReport.AddParam(Trim$(cboCommitee2.Text), "COMMITTE_2")
   Call mClsReport.AddParam(Trim$(cboCommitee3.Text), "COMMITTE_3")

   Call mClsReport.AddParam(Trim$(txtPosition1.Text), "POSITION_1")
   Call mClsReport.AddParam(Trim$(txtPosition2.Text), "POSITION_2")
   Call mClsReport.AddParam(Trim$(txtPosition3.Text), "POSITION_3")
   
   Call mClsReport.AddParam(mProductType, "PRODUCT_TYPE")

   '************* Preview Report *********************
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
   '************** Show Report ************************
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

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate_Master Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If

   iMode = Ready
   dMode = Initial
   
   Call ClearScreen(False, True)
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   If Not LoadData Then GoTo BEFORE_EXIT
   Call FillDetails
   
   mLock.UnlockUI
   
   If txtDocNo.Visible And txtDocNo.enabled Then txtDocNo.SetFocus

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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopUpJN5
   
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

Private Sub grdEX_Click()
On Error GoTo ErrHandle
If Not mLock.lockUI Then
   Exit Sub
End If

   Call FillDetails

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
If Not mLock.lockUI Then
   Exit Sub
End If
   
   Call FillDetails
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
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

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If iMode <> Add Then GoTo BEFORE_EXIT
   
   dMode = Initial
   
   Call ClearGrid
   Call ClearDetailData
   Call SetDetailMode(dMode)
   
   cmdGetOffEquip.enabled = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   
   iMode = Initial
   dMode = Initial
   
   Call ClearScreen(True)
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   If iMode = Initial Then
      mJN5IntDocNo = Trim$(txtDocNo.Text)
   End If
   
   If Not KeyCode = vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   
   If Not LoadData Then GoTo BEFORE_EXIT
   Call FillDetails
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If
   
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

