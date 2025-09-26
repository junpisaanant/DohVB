VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA19 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7575
   ClientLeft      =   1020
   ClientTop       =   1590
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7575
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancelAdjust 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10305
      TabIndex        =   75
      Top             =   7140
      Width           =   1335
   End
   Begin VB.CommandButton cmdSaveAdjust 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8880
      TabIndex        =   74
      Top             =   7140
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelConfirm 
      Caption         =   "ยกเลิกการปรับยอด"
      Height          =   375
      Left            =   5700
      TabIndex        =   62
      Top             =   7140
      Width           =   1695
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยันการปรับยอด"
      Height          =   375
      Left            =   5700
      TabIndex        =   9
      Top             =   6720
      Width           =   1695
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2880
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   60
      TabIndex        =   0
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1470
      TabIndex        =   1
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8865
      TabIndex        =   3
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4290
      TabIndex        =   2
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   465
         Left            =   120
         TabIndex        =   65
         Top             =   6120
         Width           =   11445
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   540
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9360
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   120
            Width           =   2025
            _ExtentX        =   3572
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.Label Label3 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5430
            TabIndex        =   73
            Top             =   120
            Width           =   735
         End
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   8370
            TabIndex        =   72
            Top             =   120
            Width           =   915
         End
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2580
            TabIndex        =   71
            Top             =   120
            Width           =   855
         End
         Begin VB.Label Label10 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   0
            TabIndex        =   70
            Top             =   120
            Width           =   555
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         Height          =   4785
         Left            =   120
         TabIndex        =   10
         Top             =   1350
         Width           =   11415
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   9900
            TabIndex        =   57
            Top             =   1950
            Width           =   1335
         End
         Begin VB.CommandButton cmdFineMake 
            Caption         =   "..."
            Height          =   315
            Left            =   2010
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   1950
            Width           =   375
         End
         Begin VB.CommandButton cmdFineMat 
            Caption         =   "..."
            Height          =   315
            Left            =   2685
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   2310
            Width           =   375
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00E8EFE0&
            Height          =   855
            Left            =   1035
            TabIndex        =   11
            Top             =   3360
            Width           =   9585
            Begin VB.OptionButton optAdjustTypeP 
               BackColor       =   &H00E8EFE0&
               Caption         =   "จ่าย"
               Height          =   255
               Left            =   1020
               TabIndex        =   13
               Top             =   510
               Width           =   735
            End
            Begin VB.OptionButton optAdjustTypeR 
               BackColor       =   &H00E8EFE0&
               Caption         =   "รับ"
               Height          =   255
               Left            =   1020
               TabIndex        =   12
               Top             =   150
               Width           =   735
            End
            Begin EMS.SmartTextBox txtPrice 
               Height          =   315
               Left            =   5250
               TabIndex        =   14
               Top             =   270
               Width           =   1515
               _ExtentX        =   2672
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtQuantity 
               Height          =   315
               Left            =   2700
               TabIndex        =   15
               Top             =   270
               Width           =   1245
               _ExtentX        =   2196
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   7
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
               Left            =   7725
               TabIndex        =   16
               TabStop         =   0   'False
               Top             =   270
               Width           =   1650
               _ExtentX        =   2910
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   3
               MaxValue        =   0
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
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคารวม"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7050
               TabIndex        =   20
               Top             =   330
               Width           =   630
            End
            Begin VB.Label lblAujustType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ปรับยอด"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   195
               TabIndex        =   19
               Top             =   330
               Width           =   600
            End
            Begin VB.Label lblQuatity 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   2160
               TabIndex        =   18
               Top             =   330
               Width           =   495
            End
            Begin VB.Label lblPrice 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาต่อหน่วย"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   4245
               TabIndex        =   17
               Top             =   330
               Width           =   960
            End
         End
         Begin EMS.SmartTextBox txtMatSize 
            Height          =   315
            Left            =   1260
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   3030
            Width           =   4590
            _ExtentX        =   8096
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
         Begin EMS.SmartTextBox txtMatName 
            Height          =   315
            Left            =   3075
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   2310
            Width           =   2775
            _ExtentX        =   4895
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1260
            TabIndex        =   24
            Top             =   4365
            Width           =   7980
            _ExtentX        =   14076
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
         Begin EMS.SmartTextBox txtTypeName 
            Height          =   315
            Left            =   2040
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   2670
            Width           =   3810
            _ExtentX        =   6720
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtUnit 
            Height          =   315
            Left            =   7860
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   1950
            Width           =   1635
            _ExtentX        =   2884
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
         Begin EMS.SmartTextBox txtTotStock 
            Height          =   315
            Left            =   7860
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   2310
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
            MaxValue        =   99999999
            MaxLength       =   8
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
         Begin EMS.SmartTextBox txtTypeCode 
            Height          =   315
            Left            =   1260
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   2670
            Width           =   735
            _ExtentX        =   1296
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
         Begin EMS.SmartTextBox txtMatCode 
            Height          =   315
            Left            =   1260
            TabIndex        =   29
            Top             =   2310
            Width           =   1425
            _ExtentX        =   2514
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
         Begin EMS.SmartTextBox txtTotStockAf 
            Height          =   315
            Left            =   7860
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   2670
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
            MaxValue        =   99999999
            MaxLength       =   8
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
            Height          =   1725
            Left            =   120
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   120
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   3043
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSA19.frx":0000
            FormatStyle(2)  =   "frmEMSSA19.frx":015C
            FormatStyle(3)  =   "frmEMSSA19.frx":020C
            FormatStyle(4)  =   "frmEMSSA19.frx":02C0
            FormatStyle(5)  =   "frmEMSSA19.frx":0398
            FormatStyle(6)  =   "frmEMSSA19.frx":0450
            FormatStyle(7)  =   "frmEMSSA19.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA19.frx":0550
         End
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   2415
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   1950
            Width           =   3435
            _ExtentX        =   6059
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1260
            TabIndex        =   55
            Top             =   1950
            Width           =   735
            _ExtentX        =   1296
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
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   9900
            TabIndex        =   61
            Top             =   2670
            Width           =   1335
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   315
            Left            =   9900
            TabIndex        =   58
            Top             =   2310
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   315
            Left            =   9900
            TabIndex        =   59
            Top             =   2670
            Width           =   1335
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9900
            TabIndex        =   60
            Top             =   2310
            Width           =   1335
         End
         Begin VB.Label lblMatMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   600
            TabIndex        =   56
            Top             =   2010
            Width           =   585
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   510
            TabIndex        =   37
            Top             =   4365
            Width           =   675
         End
         Begin VB.Label lblMatSize 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ขนาดพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   480
            TabIndex        =   36
            Top             =   3090
            Width           =   705
         End
         Begin VB.Label lblMatCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   225
            TabIndex        =   35
            Top             =   2370
            Width           =   960
         End
         Begin VB.Label lblMatType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   315
            TabIndex        =   34
            Top             =   2730
            Width           =   870
         End
         Begin VB.Label lblUnit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7110
            TabIndex        =   33
            Top             =   2010
            Width           =   645
         End
         Begin VB.Label lblTotStock 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดคงเหลือ"
            Height          =   195
            Left            =   6975
            TabIndex        =   32
            Top             =   2370
            Width           =   840
         End
         Begin VB.Label lblTotStockAf 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดคงเหลือหลังปรับยอด"
            Height          =   195
            Left            =   6105
            TabIndex        =   31
            Top             =   2730
            Width           =   1710
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   345
         Left            =   30
         TabIndex        =   7
         Top             =   6240
         Width           =   11385
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1185
         Left            =   120
         TabIndex        =   38
         Top             =   150
         Width           =   11415
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3075
            TabIndex        =   77
            TabStop         =   0   'False
            Top             =   75
            Width           =   5055
            _ExtentX        =   8916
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   1920
            TabIndex        =   78
            Top             =   75
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Left            =   2715
            Style           =   1  'Graphical
            TabIndex        =   79
            TabStop         =   0   'False
            Top             =   75
            Width           =   330
         End
         Begin VB.CommandButton cmdFindDocNo 
            Caption         =   "..."
            Height          =   315
            Left            =   4020
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   450
            Width           =   405
         End
         Begin VB.CommandButton cmdDocDate 
            Height          =   300
            Left            =   7770
            Style           =   1  'Graphical
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   450
            Width           =   375
         End
         Begin VB.CommandButton cmdAdjustDate 
            Height          =   300
            Left            =   7770
            Style           =   1  'Graphical
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   810
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDocDate 
            Height          =   300
            Left            =   6720
            TabIndex        =   42
            Top             =   450
            Width           =   990
            _ExtentX        =   1746
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1920
            TabIndex        =   43
            Top             =   450
            Width           =   2055
            _ExtentX        =   3625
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
         Begin MSMask.MaskEdBox mskAdjustDate 
            Height          =   300
            Left            =   6720
            TabIndex        =   44
            Top             =   810
            Width           =   990
            _ExtentX        =   1746
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1920
            TabIndex        =   45
            Top             =   810
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         End
         Begin EMS.SmartTextBox txtPeriod 
            Height          =   315
            Left            =   3690
            TabIndex        =   46
            Top             =   810
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   600
            TabIndex        =   76
            Top             =   135
            Width           =   1260
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ -"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   9150
            TabIndex        =   64
            Top             =   855
            Width           =   555
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8700
            TabIndex        =   63
            Top             =   645
            Width           =   45
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   945
            TabIndex        =   51
            Top             =   870
            Width           =   870
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   930
            TabIndex        =   50
            Top             =   510
            Width           =   885
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5820
            TabIndex        =   49
            Top             =   510
            Width           =   840
         End
         Begin VB.Label lblAdjustDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับยอด"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5730
            TabIndex        =   48
            Top             =   870
            Width           =   915
         End
         Begin VB.Label lblPeriod 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งวด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3300
            TabIndex        =   47
            Top             =   870
            Width           =   270
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10290
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   4
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSSA19"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME As String = "frmEMSSA19"
Private Const TITLE_NAME As String = "การปรับยอดคงเหลือ"
Private Const SCREEN_ID As String = "EMSSA19"

Private mOfficeMatAdjID As String
Private m_FLAG As Boolean
Private mDocStatus As String
Private mBlnSearchOrg As Boolean

Private iMode As Enum_ScrMode
Private iDMode As Enum_ScrMode


Public Event UnloadForm()

Private Enum GCOL
   C_ADJUST_ORDER = 0
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_OFFICE_MAT_MAKE_CODE
   C_UNIT_SHORT_NAME
   C_TOT_STOCK
   C_TOT_STOCK_AF
   C_ADJUST_TYPE
   C_QUANTITY
   C_PRICE
   C_TOATAL_PRICE
   C_REMARK
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_SIZE
   C_OFFICE_MAT_MAKE_NAME
   C_UNIT_CODE
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_TYPE_ID
   C_UNIT_ID
   C_CAN_EDIT_MAKE
   C_COUNT
End Enum

Private Enum SpMode
   iApprove = 0
   iCancelApprove
   iNormal
End Enum

Private mCOfficeMat As clsOfficeMat
Private mCMake As clsMake
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mClsOrg As clsOrg

Public Property Let P_ADJ_ID(sAdjId As String)
   mOfficeMatAdjID = sAdjId
End Property

Public Property Let P_ADJ_ORG_ID(sAdjOrgId As String)
   If mClsOrg Is Nothing Then
      Set mClsOrg = New clsOrg
      
      mClsOrg.Org_ID = sAdjOrgId
   End If
End Property

Public Property Let P_FLAG(sFlag As Boolean)
   m_FLAG = sFlag
End Property

'-------------------------------------- F(x) = [int((x^2)/(3.5x+5)dx)] ---------------------------------

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignLeft, , , False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทวัสดุ", 3, jgexAlignLeft) 'mat_type
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขวัสดุ", 3, jgexAlignLeft) 'mat_code
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อวัสดุ", 4, jgexAlignLeft) 'mat_name
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft) 'unit_short_name
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 2, jgexAlignRight) 'tot_stock
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือหลังปรับยอด", 4, jgexAlignRight) 'tot_stock +- quatity
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปรับยอด", 3, jgexAlignLeft) 'adjust_type
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight) 'quatity
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight) 'price
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 3, jgexAlignRight) 'price * quatity
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft) 'remark
   
   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
    
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   cmdCancelConfirm.Top = cmdConfirm.Top
   i = 0
   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdOrg, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True, , gMaxLengthRemark250)

   Call SetSmartTextBoxProperty(txtDocNo, i, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cmdFindDocNo, i)
   
   Call SetCtrlProperty(mskDocDate, i)
   Call SetCtrlProperty(cmdDocDate, i)
   
   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
   Call SetSmartTextBoxProperty(txtPeriod, i, , eNumberOnly, 2, Align_Center)
   
   Call SetCtrlProperty(mskAdjustDate, i)
   Call SetCtrlProperty(cmdAdjustDate, i)
   
   Call SetCtrlProperty(grdData, i)
   
   Call SetSmartTextBoxProperty(txtMakeCode, i, , , gMaxLengthMatMakeCode, Align_Center)
   Call SetCtrlProperty(cmdFineMake, i)
   Call SetSmartTextBoxProperty(txtMakeName, i, True)
   
   Call SetSmartTextBoxProperty(txtMatCode, i, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cmdFineMat, i)
   Call SetSmartTextBoxProperty(txtMatName, i, True)
   
   Call SetSmartTextBoxProperty(txtTypeCode, i, True)
   Call SetSmartTextBoxProperty(txtTypeName, i, True)
   
   Call SetSmartTextBoxProperty(txtMatSize, i, True)
   
   Call SetSmartTextBoxProperty(txtUnit, i, True)
   Call SetSmartTextBoxProperty(txtTotStock, i, True, eNumberHasComma)
   Call SetSmartTextBoxProperty(txtTotStockAf, i, True, eNumberHasComma)
   
   Call SetCtrlProperty(optAdjustTypeR, i)
   Call SetCtrlProperty(optAdjustTypeP, i)
   
   Call SetSmartTextBoxProperty(txtQuantity, i, , eNumberHasComma, , , FORMAT_6_DIGIT)
   Call SetSmartTextBoxProperty(txtPrice, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtTotalPrice, i, True, eCurrency)
   
   Call SetSmartTextBoxProperty(txtRemark, i, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(cmdAddDetail, i)
   Call SetCtrlProperty(cmdEditDetail, i)
   Call SetCtrlProperty(cmdDeleteDetail, i)
   
   Call SetCtrlProperty(cmdSaveDetail, i)
   Call SetCtrlProperty(cmdCancelDetail, i)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   
   Call SetCtrlProperty(cmdConfirm, i)
   Call SetCtrlProperty(cmdCancelConfirm, i)
   
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   
   Call SetCtrlProperty(cmdSaveAdjust, i)
   Call SetCtrlProperty(cmdCancelAdjust, i)
   
   cmdSaveAdjust.Top = cmdSave.Top: cmdSaveAdjust.Visible = False: cmdSaveAdjust.Enabled = False
   cmdCancelAdjust.Top = cmdCancel.Top: cmdCancelAdjust.Visible = False: cmdCancelAdjust.Enabled = False
   
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode, Optional ByVal pBlnOrgChange As Boolean = False)
On Error GoTo ErrHandle
Dim TmpButtonStage As Boolean

   cmdSaveAdjust.Visible = False: cmdSaveAdjust.Enabled = False
   cmdCancelAdjust.Visible = False: cmdCancelAdjust.Enabled = False
   
   Call SetApproveMode(iNormal)

   Select Case ScrMode
      Case Initial, Ready
         
         mskOrgCode.Enabled = mBlnSearchOrg
         cmdOrg.Enabled = mBlnSearchOrg
         txtDocNo.Enabled = True
         cmdFindDocNo.Enabled = cBoolTag(cmdSearch.tag)
         
         mskDocDate.Enabled = False
         cmdDocDate.Enabled = False
         
         mskAdjustDate.Enabled = False
         cmdAdjustDate.Enabled = False
         
         If ScrMode = Ready Then
            TmpButtonStage = GetCondition(mDocStatus, CONST_DOC_STATUS_ADJ_DRAFT, _
                                                      CONST_DOC_STATUS_ADJUSTED, _
                                                      True, False)
            cmdConfirm.Visible = TmpButtonStage
            cmdConfirm.Enabled = IIf(TmpButtonStage, cBoolTag(cmdConfirm.tag), TmpButtonStage)
            
            cmdCancelConfirm.Visible = Not TmpButtonStage
            cmdCancelConfirm.Enabled = IIf(Not TmpButtonStage, cBoolTag(cmdCancelConfirm.tag), TmpButtonStage)
            
            cmdEdit.Enabled = IIf(TmpButtonStage, cBoolTag(cmdEdit.tag), TmpButtonStage)
            cmdDelete.Enabled = IIf(TmpButtonStage, cBoolTag(cmdDelete.tag), TmpButtonStage)
         Else
            cmdConfirm.Visible = False
            cmdCancelConfirm.Visible = False
            
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         End If
         
         If gUser.Org_ID <> mClsOrg.Org_ID Then
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         End If
         
         If Not pBlnOrgChange Then
            mLock.UnlockUI
            If txtDocNo.Visible And txtDocNo.Enabled Then
               txtDocNo.SetFocus
            End If
         End If
         
      Case Add, Edit
      
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
         txtDocNo.Enabled = True
         cmdFindDocNo.Enabled = False
         
         mskDocDate.Enabled = True
         cmdDocDate.Enabled = True
         
         mskAdjustDate.Enabled = False
         cmdAdjustDate.Enabled = False
         
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
         
         If mCArray(grdData.row, GCOL.C_CAN_EDIT_MAKE) = "N" Then
            txtMakeCode.Enabled = False
            txtMakeCode.Locked = True
            cmdFineMake.Enabled = False
         Else
            txtMakeCode.Enabled = True
            txtMakeCode.Locked = False
            cmdFineMake.Enabled = True
         End If
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailzButton(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   If iMode = Initial Or iMode = Ready Then
      cmdAddDetail.Visible = False
      cmdEditDetail.Visible = False
      cmdDeleteDetail.Visible = False
      
      cmdSaveDetail.Visible = False
      cmdCancelDetail.Visible = False
   Else
      Select Case ScrMode
         Case Initial
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = True
            cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
            cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
            
            cmdSaveDetail.Visible = False: cmdSaveDetail.Enabled = False
            cmdCancelDetail.Visible = False: cmdCancelDetail.Enabled = False
            
         Case Ready
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = True
            cmdEditDetail.Visible = True: cmdEditDetail.Enabled = True
            cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = True
            
            cmdSaveDetail.Visible = False: cmdSaveDetail.Enabled = False
            cmdCancelDetail.Visible = False: cmdCancelDetail.Enabled = False
            
         Case Add
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
            cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
            cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
            
            cmdSaveDetail.Visible = True: cmdSaveDetail.Enabled = True
            cmdCancelDetail.Visible = True: cmdCancelDetail.Enabled = True
      End Select
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailButton")
   Err.Raise gErrhandler.LastErrNo, "SetDetailButton", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Call SetDetailzButton(ScrMode)
   
   Select Case ScrMode
      Case Initial
         txtMakeCode.Enabled = False
         txtMakeCode.Locked = True
         cmdFineMake.Enabled = False
         txtMatCode.Enabled = False
         cmdFineMat.Enabled = False
         
         optAdjustTypeR.Enabled = False
         optAdjustTypeP.Enabled = False
         txtQuantity.Enabled = False
         txtPrice.Enabled = False
         
         txtRemark.Enabled = False
         
      Case Ready, Add
         txtMakeCode.Enabled = True
         txtMakeCode.Locked = False
         cmdFineMake.Enabled = True
         txtMatCode.Enabled = True
         cmdFineMat.Enabled = True
         
         optAdjustTypeR.Enabled = True
         optAdjustTypeP.Enabled = True
         txtQuantity.Enabled = True
         txtPrice.Enabled = True
      
         txtRemark.Enabled = True
         
         If ScrMode = Add Then
            grdData.Enabled = False
         Else
            grdData.Enabled = True
         End If
         
         If optAdjustTypeP.value Then
            txtMakeCode.Enabled = False
            txtMakeCode.Locked = True
            cmdFineMake.Enabled = False
            
            txtPrice.Enabled = False
         Else
            If mCArray.ItemCount > 0 Then
               If mCArray(grdData.row, GCOL.C_CAN_EDIT_MAKE) = "N" Then
                  txtMakeCode.Enabled = False
                  txtMakeCode.Locked = True
                  cmdFineMake.Enabled = False
               Else
                  txtMakeCode.Enabled = True
                  txtMakeCode.Locked = False
                  cmdFineMake.Enabled = True
               End If
            Else
               txtMakeCode.Enabled = True
               txtMakeCode.Locked = False
               cmdFineMake.Enabled = True
            End If
            
            txtPrice.Enabled = True
         End If
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle
Dim iRow As Integer
Dim justColor As Boolean

   If grdData.row = 0 Then GoTo BEFORE_EXIT
   
   If iMode = Ready Then
      justColor = True
   Else
      justColor = False
   End If
   
   iRow = grdData.row
   
   txtMakeCode.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_MAKE_CODE)
   txtMakeName.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_MAKE_NAME)
   
   txtMatCode.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_CODE)
   txtMatCode.id = mCArray(iRow, GCOL.C_OFFICE_MAT_ID)
   txtMatName.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_NAME)
   
   If mCArray(iRow, GCOL.C_CAN_EDIT_MAKE) = "N" Then
      txtMatName.id = mCArray(iRow, GCOL.C_OFFICE_MAT_MAKE_ID)
   Else
      txtMatName.id = ""
   End If
   
   txtTypeCode.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_TYPE_CODE)
   txtTypeName.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_TYPE_NAME)
   
   txtMatSize.Text = mCArray(iRow, GCOL.C_OFFICE_MAT_SIZE)
   
   txtUnit.Text = mCArray(iRow, GCOL.C_UNIT_SHORT_NAME)
   txtTotStock.Text = mCArray(iRow, GCOL.C_TOT_STOCK)
   txtTotStockAf.Text = mCArray(iRow, GCOL.C_TOT_STOCK_AF)
   
   optAdjustTypeR.value = GetCondition(mCArray(iRow, GCOL.C_ADJUST_TYPE), CONST_TEXT_ADJUST_TYPE_R, CONST_TEXT_ADJUST_TYPE_P, True, False)
   optAdjustTypeP.value = Not optAdjustTypeR.value
   
   txtQuantity.Text = mCArray(iRow, GCOL.C_QUANTITY)
   
   If optAdjustTypeR.value Then
      txtPrice.Text = mCArray(iRow, GCOL.C_PRICE)
      txtTotalPrice.Text = val(UnFormat_Number(txtQuantity.Text)) * val(UnFormat_Number(txtPrice.Text))
      Call SetRecUI(justColor)
   ElseIf optAdjustTypeP.value Then
      txtPrice.Text = ""
      txtTotalPrice.Text = ""
      Call SetPayUI(justColor)
   End If
   
   txtRemark.Text = mCArray(iRow, GCOL.C_REMARK)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub OnDocNoChange()
On Error GoTo ErrHandle

   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   
   Call ClearScreen(True)
   
   iMode = Initial
   iDMode = Initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnDocNoChange")
   Err.Raise gErrhandler.LastErrNo, "OnDocNoChange", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData(Optional ValidateType As enum_ValidateType) As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True, mClsOrg) Then
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDocNo.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblDocNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDocDate.Text, lblDocDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskDocDate.Visible And mskDocDate.Enabled Then
         mskDocDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If ValidateType = VALIDATE_CONFIRM Then
      If Not AccValidate_Date(mskAdjustDate.Text, lblAdjustDate.Caption, True, True) Then
         mLock.UnlockUI
         If mskAdjustDate.Visible And mskAdjustDate.Enabled Then
            mskAdjustDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If Trim$(txtBudgetYear.Text) = "" Then
            MsgBox GetMsg(Missing_Data, lblBudgetYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtBudgetYear.Enabled Then
               txtBudgetYear.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Not txtBudgetYear.Text = GetBudgetYear(mskAdjustDate.Text) Then
            MsgBox GetMsg(Invalid_Data, lblBudgetYear.Caption, " ปีงบประมาณไม่ตรงกับวันที่ปรับยอด"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
               txtBudgetYear.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Trim$(txtPeriod.Text) = "" Then
            MsgBox GetMsg(Missing_Data, lblPeriod.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtPeriod.Visible And txtPeriod.Enabled Then
               txtPeriod.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Not txtPeriod.Text = GetPeriod(mskAdjustDate.Text) Then
            MsgBox GetMsg(Invalid_Data, lblPeriod.Caption, " งวดไม่ตรงกับวันที่ปรับยอด"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtPeriod.Visible And txtPeriod.Enabled Then
               txtPeriod.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      
         If Not AccValidate_Date_Compare(mskAdjustDate.Text, mskDocDate.Text, _
                                          lblAdjustDate.Caption, lblDocDate.Caption, _
                                          DATECMP_LESSER) Then
            mLock.UnlockUI
            If mskAdjustDate.Visible And mskAdjustDate.Enabled Then
               mskAdjustDate.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If grdData.ItemCount = 0 Then
      MsgBox GetMsg(Require_Data_InGrid, " ข้อมูลปรับยอด "), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdAddDetail.Visible And cmdAddDetail.Enabled Then
         cmdAddDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailData(ValidateType As enum_ValidateType) As Boolean
On Error GoTo ErrHandle

   ValidateDetailData = False

   If txtMakeCode.Enabled Then
      If Not AccValidate_Lengh(txtMakeCode.Text, lblMatMake.Caption, 1, 5) Then
         mLock.UnlockUI
         If txtMakeCode.Visible And txtMakeCode.Enabled Then
            txtMakeCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If txtMakeCode.Text <> "" Then
            If Not GetOfficeMatMake(txtMakeCode, txtMakeName) Then
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If
   
   If Trim$(txtMatCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMatCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMatCode.Visible And txtMatCode.Enabled Then
         txtMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not GetOfficeMat(txtMatCode, txtMatName, mCOfficeMat) Then
         mLock.UnlockUI
         If txtMatCode.Enabled And txtMatCode.Visible Then
            txtMatCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      Call FillMat(mCOfficeMat)
   End If
   
   If Not optAdjustTypeR.value And Not optAdjustTypeP.value Then
      Call GetResMsg(0, GetMsg(Missing_Data, " ประเภทการปรับยอด "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If optAdjustTypeR.Visible And optAdjustTypeR.Enabled Then
         optAdjustTypeR.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtQuantity.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblQuatity.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtQuantity.Visible And txtQuantity.Enabled Then
         txtQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not AccValidate_Number(txtQuantity.Text, lblQuatity.Caption, True, True) Then
         mLock.UnlockUI
         If txtQuantity.Visible And txtQuantity.Enabled Then
            txtQuantity.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If optAdjustTypeR.value Then
      If Trim$(txtPrice.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPrice.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPrice.Visible And txtPrice.Enabled Then
            txtPrice.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If Not AccValidate_Number(txtPrice.Text, lblPrice.Caption, True, True) Then
            mLock.UnlockUI
            If txtPrice.Visible And txtPrice.Enabled Then
               txtPrice.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   Select Case ValidateType
      Case VALIDATE_INSERT
         If Not ChkDupGridData(mCArray, txtMatCode.id, grdData.ItemCount + 1, GCOL.C_OFFICE_MAT_ID) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, lblMatCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtMatCode.Visible And txtMatCode.Enabled Then
               txtMatCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Case VALIDATE_UPDATE
         If Not ChkDupGridData(mCArray, txtMatCode.id, grdData.row, GCOL.C_OFFICE_MAT_ID) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, lblMatCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtMatCode.Visible And txtMatCode.Enabled Then
               txtMatCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   End Select

ValidateDetailData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailData")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Sub Calculate_Remain_Quantity()
On Error GoTo ErrHandle

   If optAdjustTypeP.value Then
      If Trim$(txtTotStock.Text) <> "" And Trim$(txtQuantity.Text) <> "" Then
         txtTotStockAf.Text = val(txtTotStock.Text) - val(UnFormat_Number(txtQuantity.Text))
      Else
         txtTotStockAf.Text = ""
      End If
   
   ElseIf optAdjustTypeR.value Then
      If Trim$(txtTotStock.Text) <> "" And Trim$(txtQuantity.Text) <> "" Then
         txtTotStockAf.Text = val(txtTotStock.Text) + val(UnFormat_Number(txtQuantity.Text))
      Else
         txtTotStockAf.Text = ""
      End If
   
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calculate_Remain_Quantity")
   Err.Raise gErrhandler.LastErrNo, "Calculate_Remain_Quantity", gErrhandler.LastErrMsg
End Sub

'------------------------------------- TRANSACTION ACTION ------------------------------------

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim i As Integer

Dim AdjType As String

InsertData = False

   sServiceName = "E10_InsAdjust"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", DateDMY2YMD(mskDocDate.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT

   For i = 0 To mCArray.ItemCount - 1
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_ID", mCArray(i + 1, GCOL.C_OFFICE_MAT_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "UNIT_ID", mCArray(i + 1, GCOL.C_UNIT_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_MAKE_ID", mCArray(i + 1, GCOL.C_OFFICE_MAT_MAKE_ID), i) Then GoTo BEFORE_EXIT
      
      AdjType = GetCondition(mCArray(i + 1, GCOL.C_ADJUST_TYPE), CONST_TEXT_ADJUST_TYPE_P, CONST_TEXT_ADJUST_TYPE_R, CONST_ADJUST_TYPE_P, CONST_ADJUST_TYPE_R)
      If Not SASDAddVar_Array(gSaSc, lngSin, "ADJUST_TYPE", AdjType, i) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", UnFormat_Number(mCArray(i + 1, GCOL.C_QUANTITY), 0), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "PRICE", UnFormat_Number(mCArray(i + 1, GCOL.C_PRICE)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REMARK", mCArray(i + 1, GCOL.C_REMARK), i) Then GoTo BEFORE_EXIT
   Next i

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mOfficeMatAdjID = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_ADJUST_ID")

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
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim i As Integer
Dim AdjType As String

UpdateData = False

   sServiceName = "E10_UpdAdjust"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ADJUST_ID", mOfficeMatAdjID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", DateDMY2YMD(mskDocDate.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT

   For i = 0 To mCArray.ItemCount - 1
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_ID", mCArray(i + 1, GCOL.C_OFFICE_MAT_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "UNIT_ID", mCArray(i + 1, GCOL.C_UNIT_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_MAKE_ID", mCArray(i + 1, GCOL.C_OFFICE_MAT_MAKE_ID), i) Then GoTo BEFORE_EXIT
      
      AdjType = GetCondition(mCArray(i + 1, GCOL.C_ADJUST_TYPE), CONST_TEXT_ADJUST_TYPE_P, CONST_TEXT_ADJUST_TYPE_R, CONST_ADJUST_TYPE_P, CONST_ADJUST_TYPE_R)
      If Not SASDAddVar_Array(gSaSc, lngSin, "ADJUST_TYPE", AdjType, i) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", UnFormat_Number(mCArray(i + 1, GCOL.C_QUANTITY), 0), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "PRICE", UnFormat_Number(mCArray(i + 1, GCOL.C_PRICE)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REMARK", mCArray(i + 1, GCOL.C_REMARK), i) Then GoTo BEFORE_EXIT
   Next i

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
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
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

DeleteData = False

   sServiceName = "E10_DelAdjust"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ADJUST_ID", mOfficeMatAdjID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Public Function GetData(Optional ByVal pBlnLockUI As Boolean = False) As Boolean
On Error GoTo ErrHandle
If pBlnLockUI Then
   If Not mLock.LockUI Then
      Exit Function
   End If
End If

Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

Dim sDocNo As String
Dim sDocID As String

Dim i As Integer
Dim Rowcount As Integer
Dim cls As clsPipeData
Dim pData() As String

Dim TempDate As String
Dim sOrgId As String

GetData = False

   mCArray.Clear

   sServiceName = "E10_GetAdjust"

   sDocNo = txtDocNo.Text

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If mClsOrg.Org_ID = "" Then
      mClsOrg.Org_ID = gUser.Org_ID
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mClsOrg.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ADJUST_ID", mOfficeMatAdjID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   mOfficeMatAdjID = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_ADJUST_ID")
   sOrgId = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   Call GetOrgById(mClsOrg, sOrgId)
   If mClsOrg.ORG_FULLCODE <> "" Then
      mskOrgCode.Text = mClsOrg.ORG_FULLCODE
   Else
      mskOrgCode.Text = gConstOrgAddressMask
   End If
   mskOrgCode.tag = mClsOrg.Org_ID
   txtOrgName.Text = mClsOrg.Org_Name
      
   txtDocNo.Text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   mskDocDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DOC_DATE"))
   
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   txtPeriod.Text = SASDGetValue(gSaSc, lngSout, "PERIOD")
   
   TempDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "ADJUST_DATE"))
   mskAdjustDate.Text = IIf(TempDate = "", gConstMskDate, TempDate)
   
   mDocStatus = SASDGetValue(gSaSc, lngSout, "STATUS")
   lblStatus.Caption = "สถานะ - " & GetCondition(SASDGetValue(gSaSc, lngSout, "STATUS"), _
                                    CONST_DOC_STATUS_ADJ_DRAFT, _
                                    CONST_DOC_STATUS_ADJUSTED, _
                                    CONST_TEXT_DOC_STATUS_ADJ_DRAFT, _
                                    CONST_TEXT_DOC_STATUS_ADJUSTED)

   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   Rowcount = val(SASDGetValue(gSaSc, lngSout, "DROW_CNT"))
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls
      Call .init(gSaSc, ColumnPipe, Rowcount, GCOL.C_COUNT, lngSout)
   
      Call .SetValue(GCOL.C_ADJUST_ORDER, "ADJUST_ORDER")
      Call .SetValue(GCOL.C_ADJUST_TYPE, "ADJUST_TYPE")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_SIZE, "OFFICE_MAT_SIZE")
      
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      
      Call .SetValue(GCOL.C_PRICE, "PRICE")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_REMARK, "REMARK")

      Call .SetValue(GCOL.C_TOT_STOCK, "TOT_STOCK")

      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_CAN_EDIT_MAKE, "CAN_EDIT_MAKE")
   
      For i = 0 To Rowcount - 1
         pData(GCOL.C_ADJUST_ORDER) = .GetValue(GCOL.C_ADJUST_ORDER)
                                                            
         pData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         
         pData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         pData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         
         pData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         pData(GCOL.C_OFFICE_MAT_SIZE) = .GetValue(GCOL.C_OFFICE_MAT_SIZE)
         
         pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
         pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
         
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         
         pData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         
         pData(GCOL.C_TOT_STOCK) = Format_Number(.GetValue(GCOL.C_TOT_STOCK), 0)
         pData(GCOL.C_ADJUST_TYPE) = .GetValue(GCOL.C_ADJUST_TYPE)
         
         If pData(GCOL.C_ADJUST_TYPE) = "R" Then
            pData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
            pData(GCOL.C_TOATAL_PRICE) = Format_Number(val(UnFormat_Number(pData(GCOL.C_PRICE)) * val(UnFormat_Number(pData(GCOL.C_QUANTITY)))))
            
         ElseIf pData(GCOL.C_ADJUST_TYPE) = "P" Then
            Call .GetValue(GCOL.C_PRICE)
            
            pData(GCOL.C_PRICE) = ""
            pData(GCOL.C_TOATAL_PRICE) = ""
            
         End If
         
         If mDocStatus = CONST_DOC_STATUS_ADJUSTED Then
            pData(GCOL.C_TOT_STOCK_AF) = Format_Number( _
                                             GetCondition(pData(GCOL.C_ADJUST_TYPE), "R", "P", _
                                                      val(UnFormat_Number(pData(GCOL.C_TOT_STOCK), 0)) + val(UnFormat_Number(pData(GCOL.C_QUANTITY), 0)), _
                                                      val(UnFormat_Number(pData(GCOL.C_TOT_STOCK), 0)) - val(UnFormat_Number(pData(GCOL.C_QUANTITY), 0)) _
                                                   ), 0)
         Else
            pData(GCOL.C_TOT_STOCK_AF) = ""
         End If
                                                
         pData(GCOL.C_ADJUST_TYPE) = GetCondition(pData(GCOL.C_ADJUST_TYPE), _
                                                CONST_ADJUST_TYPE_R, _
                                                CONST_ADJUST_TYPE_P, _
                                                CONST_TEXT_ADJUST_TYPE_R, _
                                                CONST_TEXT_ADJUST_TYPE_P)

         pData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         pData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         pData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_CAN_EDIT_MAKE) = .GetValue(GCOL.C_CAN_EDIT_MAKE)

         mCArray.Add pData
      Next i
   
   End With
   mCGridEx.Rebind
   
   Set cls = Nothing

'''   If m_FLAG Then
'''      iMode = Ready
'''      iDMode = Initial
'''
'''      Call SetMode(Me, iMode)
'''      Call SetLocalMode(iMode)
'''      Call SetDetailMode(iDMode)
'''   End If

GetData = True


BEFORE_EXIT:
   If pBlnLockUI Then
      If Not mLock Is Nothing Then mLock.UnlockUI
   End If
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If pBlnLockUI Then
      If Not mLock Is Nothing Then mLock.UnlockUI
   End If
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function ApproveAdjust() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim lngRetCode As Long
Dim sServiceName As String

Dim frmNotEnough As frmEMSSA51
Set frmNotEnough = New frmEMSSA51

ApproveAdjust = False

   sServiceName = "E10_ApproveAdjust"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ADJUST_ID", mOfficeMatAdjID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ADJUST_DATE", DateDMY2YMD(mskAdjustDate.Text)) Then GoTo BEFORE_EXIT
   If mBlnSearchOrg Then
      If Not SASDAddVar(gSaSc, lngSin, "APPROVE_OTHER_ORG", FLAG_Y) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode) Then
      If lngRetCode = RET_STOCK_NOT_ENOUGH Then
         
         frmNotEnough.P_SOUT = lngSout
         frmNotEnough.P_SHOW_DATA_ONLY = True
         
         Load frmNotEnough
         
            frmNotEnough.Show vbModal
            
         Unload frmNotEnough
         
      End If
      GoTo BEFORE_EXIT
   End If

ApproveAdjust = True

Set frmNotEnough = Nothing
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ApproveAdjust")
   Err.Raise gErrhandler.LastErrNo, "ApproveAdjust", gErrhandler.LastErrMsg
End Function

Private Function CancelApprove() As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

CancelApprove = False

   sServiceName = "E10_CancelAdjust"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ADJUST_ID", mOfficeMatAdjID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If mBlnSearchOrg Then
      If Not SASDAddVar(gSaSc, lngSin, "APPROVE_OTHER_ORG", FLAG_Y) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT

CancelApprove = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CancelApprove")
   Err.Raise gErrhandler.LastErrNo, "CancelApprove", gErrhandler.LastErrMsg
End Function

'----------------------------------------- CLEAR ZONE ----------------------------------------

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

Private Sub ClearDetail()
On Error GoTo ErrHandle

   txtMakeCode.Text = ""
   txtMakeCode.id = ""
   txtMakeName.Text = ""
   
   txtMatCode.Text = ""
   txtMatCode.id = ""
   txtMatName.Text = ""
   txtMatName.id = ""
   
   txtTypeCode.Text = ""
   txtTypeName.Text = ""
   
   txtMatSize.Text = ""
   
   txtUnit.Text = ""
   txtTotStock.Text = ""
   txtTotStockAf.Text = ""
   
   optAdjustTypeR.value = False
   optAdjustTypeP.value = False
   
   txtQuantity.Text = ""
   txtPrice.Text = ""
   txtTotalPrice.Text = ""
   
   txtRemark.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(Optional ExceptDocNo As Boolean, Optional ByVal DefaultUserOrg As Boolean = False)
On Error GoTo ErrHandle

   If Not ExceptDocNo Then
      txtDocNo.Text = ""
   End If
   
   mOfficeMatAdjID = ""
   mskDocDate.Text = gConstMskDate
   
   txtBudgetYear.Text = ""
   txtPeriod.Text = ""
   
   mskAdjustDate.Text = gConstMskDate
   
   lblStatus.Caption = ""
   
   Call ClearGrid
   Call ClearDetail
   
   txtRemark.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   
   If DefaultUserOrg Then
      Call SetDefaultUserOrg(mskOrgCode, txtOrgName, mClsOrg)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

'-------------------------------------- f(x) event --------------------------------------------------

Private Function OnSearchDocNo() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSSA50
Set frm = New frmEMSSA50
      
   Load frm
   frm.Show vbModal
   
   If frm.P_SELECTED Then
      mOfficeMatAdjID = frm.P_OFFICE_MAT_ADJUST_ID
      mClsOrg.Org_ID = frm.P_ADJUST_ORG_ID
      
      If Not GetData Then GoTo BEFORE_EXIT
      
      Call SetModeAfterGetData
      
   End If
   
   Unload frm
   Set frm = Nothing

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnSearchDocNo")
   Err.Raise gErrhandler.LastErrNo, "OnSearchDocNo", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancelConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, "ยกเลิกการปรับยอด "), _
               vbYesNo + vbQuestion, _
               MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not CancelApprove Then GoTo BEFORE_EXIT
   
   'Call ClearScreen
   If Not GetData Then GoTo BEFORE_EXIT
   Call FillData
   
   iMode = Ready
   Call SetApproveMode(iNormal)
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim OldOrgID As String
   Dim blnOrgChange As Boolean
   
   OldOrgID = mskOrgCode.tag
   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mClsOrg) Then
      GoTo BEFORE_EXIT
   End If
   blnOrgChange = (OldOrgID <> mClsOrg.Org_ID)

   If blnOrgChange Then
      Call ClearScreen
      
      iMode = Initial
      iDMode = Initial
      
      Call SetMode(Me, iMode)
      Call SetLocalMode(iMode, True)
      Call SetDetailMode(iDMode)
   End If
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

Private Sub cmdSaveAdjust_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData(VALIDATE_CONFIRM) Then GoTo BEFORE_EXIT
   If Not ApproveAdjust Then GoTo BEFORE_EXIT
   
   'Call ClearScreen
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   Call SetModeAfterGetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveAdjust_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearApproveData()
On Error GoTo ErrHandle

   txtBudgetYear.Text = ""
   txtPeriod.Text = ""
   
   mskAdjustDate.Text = gConstMskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearApproveData")
   Err.Raise gErrhandler.LastErrNo, "ClearApproveData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancelAdjust_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If cmdConfirm.Visible Then
      ClearApproveData
   ElseIf cmdCancelConfirm.Visible Then
      
   End If
   
   'Call ClearScreen
   
   If Not GetData Then GoTo BEFORE_EXIT
   Call FillData

   iMode = Ready
   Call SetApproveMode(iNormal)
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelAdjust_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetApproveMode(ScrMode As SpMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case iApprove
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
         txtDocNo.Enabled = False
         cmdFindDocNo.Enabled = False
         mskDocDate.Enabled = False
         cmdDocDate.Enabled = False
         
         txtBudgetYear.Enabled = True
         txtPeriod.Enabled = True
         mskAdjustDate.Enabled = True
         cmdAdjustDate.Enabled = True
         
         lblBudgetYear.ForeColor = CONST_TEXT_BLUE
         lblAdjustDate.ForeColor = CONST_TEXT_BLUE
         lblPeriod.ForeColor = CONST_TEXT_BLUE
         
         grdData.Enabled = False
         txtMakeCode.Enabled = False
         txtMakeCode.Locked = True
         cmdFineMake.Enabled = False
         txtMatCode.Enabled = False
         cmdFineMat.Enabled = False
         optAdjustTypeR.Enabled = False
         optAdjustTypeP.Enabled = False
         txtQuantity.Enabled = False
         txtPrice.Enabled = False
         txtRemark.Enabled = False
   
         cmdEdit.Visible = False: cmdEdit.Enabled = False
         cmdSave.Visible = False: cmdSave.Enabled = False
         cmdCancel.value = False: cmdCancel.Enabled = False
         
         cmdConfirm.Visible = True: cmdConfirm.Enabled = False
         cmdSaveAdjust.Visible = True: cmdSaveAdjust.Enabled = True
         cmdCancelAdjust.Visible = True: cmdCancelAdjust.Enabled = True

      Case iCancelApprove, iNormal

         lblBudgetYear.ForeColor = CONST_TEXT_BLACK
         lblAdjustDate.ForeColor = CONST_TEXT_BLACK
         lblPeriod.ForeColor = CONST_TEXT_BLACK
   
         txtBudgetYear.Enabled = False
         txtPeriod.Enabled = False
         mskAdjustDate.Enabled = False
      
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetApproveMode")
   Err.Raise gErrhandler.LastErrNo, "SetApproveMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle

   iMode = Edit
   Call SetMode(Me, iMode)
   Call SetApproveMode(iApprove)
   
   If mskAdjustDate.Visible And mskAdjustDate.Enabled Then
      mskAdjustDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'----------------------------------------- LOOK UP BUTTON ------------------------------------

Private Sub cmdFineMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSSA06
   Set frm = New frmEMSSA06

   frm.Show vbModal
   
   If frm.P_SELECTED Then
      txtMakeCode.Text = frm.P_MAT_MAKE_CODE
      txtMakeCode.id = frm.P_MAT_MAKE_ID
      txtMakeName.Text = frm.P_MAT_MAKE_NAME
   End If

   Set frm = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFineMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFineMat_Click()
On Error GoTo ErrHandle

   If Not OnCmdOfficeMatClick(txtMatCode, txtMatName, FLAG_Y, mCOfficeMat) Then GoTo BEFORE_EXIT

   Call FillMat(mCOfficeMat)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFineMat_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'----------------------------------------- TRANSACTION BUTTON -------------------------------------

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearScreen(, True)
   
   iMode = Add
   iDMode = Initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDMode)
   
   If txtDocNo.Visible And txtDocNo.Enabled Then
      txtDocNo.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT

   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearScreen(, True)
   
   iMode = Initial
   iDMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDMode)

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

   iMode = Edit
   iDMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDMode)
   
   If txtDocNo.Visible And txtDocNo.Enabled Then
      txtDocNo.SetFocus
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   'Call ClearScreen
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   Call SetModeAfterGetData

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
   
   If iMode = Add Then
      iMode = Initial
      Call ClearScreen(, True)
   ElseIf iMode = Edit Then
      If Not GetData Then GoTo BEFORE_EXIT
      Call FillData
      iMode = Ready
   End If

   iDMode = Initial
   
'''   m_FLAG = False
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDMode)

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

'-------------------------------------- DETAIL BUTTON ----------------------------------------

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle

   Call ClearDetail

   iDMode = Add
   Call SetDetailMode(iDMode)
   
   optAdjustTypeR.value = True
   
   If txtMakeCode.Visible And txtMakeCode.Enabled Then
      txtMakeCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
Dim iRow As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iRow = grdData.row
   
   If Not ValidateDetailData(VALIDATE_UPDATE) Then GoTo BEFORE_EXIT
   If Not UpdateGridData Then GoTo BEFORE_EXIT
   
   grdData.row = iRow
   
   Call FillData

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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle

   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการ" & TITLE_NAME), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT

   Call mCArray.Remove(grdData.row)
   mCGridEx.Rebind
   
   If mCArray.ItemCount = 0 Then
      iDMode = Initial
   Else
      iDMode = Ready
   End If
   
   Call SetDetailMode(iDMode)
   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function InsertGridData() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
ReDim pData(GCOL.C_COUNT) As String

InsertGridData = True

   pData(GCOL.C_OFFICE_MAT_MAKE_CODE) = Trim$(txtMakeCode.Text)
   pData(GCOL.C_OFFICE_MAT_MAKE_NAME) = Trim$(txtMakeName.Text)
   pData(GCOL.C_OFFICE_MAT_MAKE_ID) = txtMakeCode.id
   
   pData(GCOL.C_OFFICE_MAT_CODE) = mCOfficeMat.P_OFFICE_MAT_CODE
   pData(GCOL.C_OFFICE_MAT_NAME) = mCOfficeMat.P_OFFICE_MAT_NAME
   
   pData(GCOL.C_OFFICE_MAT_ID) = mCOfficeMat.P_OFFICE_MAT_ID
   pData(GCOL.C_CAN_EDIT_MAKE) = CStr(IIf(mCOfficeMat.P_OFFICE_MAT_MAKE_ID <> "", "N", "Y"))
   
   pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = mCOfficeMat.P_OFFICE_MAT_TYPE_CODE
   pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = mCOfficeMat.P_OFFICE_MAT_TYPE_NAME
   pData(GCOL.C_OFFICE_MAT_TYPE_ID) = mCOfficeMat.P_OFFICE_MAT_TYPE_ID
   
   pData(GCOL.C_OFFICE_MAT_SIZE) = mCOfficeMat.P_OFFICE_MAT_SIZE

   pData(GCOL.C_UNIT_ID) = mCOfficeMat.P_UNIT_ID
   pData(GCOL.C_UNIT_SHORT_NAME) = mCOfficeMat.P_UNIT_SHORT_NAME
   pData(GCOL.C_TOT_STOCK) = val(mCOfficeMat.P_AVAILABLE_STOCK)
   pData(GCOL.C_TOT_STOCK_AF) = txtTotStockAf.Text
   
   pData(GCOL.C_ADJUST_TYPE) = GetCondition(optAdjustTypeR.value, True, False, _
                                            CONST_TEXT_ADJUST_TYPE_R, _
                                            CONST_TEXT_ADJUST_TYPE_P)
                                            
   pData(GCOL.C_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   
   
   If pData(GCOL.C_ADJUST_TYPE) = CONST_TEXT_ADJUST_TYPE_R Then
      pData(GCOL.C_PRICE) = Format_Number(txtPrice.Text)
      pData(GCOL.C_TOATAL_PRICE) = Format_Number(txtTotalPrice.Text)
   ElseIf pData(GCOL.C_ADJUST_TYPE) = CONST_TEXT_ADJUST_TYPE_P Then
      pData(GCOL.C_PRICE) = ""
      pData(GCOL.C_TOATAL_PRICE) = ""
   End If
   
   pData(GCOL.C_REMARK) = txtRemark.Text
   
   mCArray.Add pData
   mCGridEx.Rebind
   
InsertGridData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertGridData")
   Err.Raise gErrhandler.LastErrNo, "InsertGridData", gErrhandler.LastErrMsg
End Function

Private Function UpdateGridData() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
ReDim pData(GCOL.C_COUNT) As String

Dim LastRowIndex As Integer

UpdateGridData = False

   pData(GCOL.C_OFFICE_MAT_MAKE_CODE) = Trim$(txtMakeCode.Text)
   pData(GCOL.C_OFFICE_MAT_MAKE_NAME) = Trim$(txtMakeName.Text)
   pData(GCOL.C_OFFICE_MAT_MAKE_ID) = txtMakeCode.id
   
   pData(GCOL.C_OFFICE_MAT_CODE) = mCOfficeMat.P_OFFICE_MAT_CODE
   pData(GCOL.C_OFFICE_MAT_NAME) = mCOfficeMat.P_OFFICE_MAT_NAME
   
   pData(GCOL.C_OFFICE_MAT_ID) = mCOfficeMat.P_OFFICE_MAT_ID
   pData(GCOL.C_CAN_EDIT_MAKE) = CStr(IIf(mCOfficeMat.P_OFFICE_MAT_MAKE_ID <> "", "N", "Y"))
   
   pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = mCOfficeMat.P_OFFICE_MAT_TYPE_CODE
   pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = mCOfficeMat.P_OFFICE_MAT_TYPE_NAME
   pData(GCOL.C_OFFICE_MAT_TYPE_ID) = mCOfficeMat.P_OFFICE_MAT_TYPE_ID
   
   pData(GCOL.C_OFFICE_MAT_SIZE) = mCOfficeMat.P_OFFICE_MAT_SIZE
   
   pData(GCOL.C_UNIT_ID) = mCOfficeMat.P_UNIT_ID
   pData(GCOL.C_UNIT_SHORT_NAME) = mCOfficeMat.P_UNIT_SHORT_NAME
   pData(GCOL.C_TOT_STOCK) = Format_Number(IIf(mCOfficeMat.P_AVAILABLE_STOCK = "", "0", mCOfficeMat.P_AVAILABLE_STOCK), 0)
   pData(GCOL.C_TOT_STOCK_AF) = txtTotStockAf.Text
   
   pData(GCOL.C_ADJUST_TYPE) = GetCondition(optAdjustTypeR.value, True, False, _
                                            CONST_TEXT_ADJUST_TYPE_R, _
                                            CONST_TEXT_ADJUST_TYPE_P)
   
   pData(GCOL.C_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   
   If pData(GCOL.C_ADJUST_TYPE) = CONST_TEXT_ADJUST_TYPE_R Then
      pData(GCOL.C_PRICE) = Format_Number(txtPrice.Text)
      pData(GCOL.C_TOATAL_PRICE) = Format_Number(txtTotalPrice.Text)
   ElseIf pData(GCOL.C_ADJUST_TYPE) = CONST_TEXT_ADJUST_TYPE_P Then
      pData(GCOL.C_PRICE) = ""
      pData(GCOL.C_TOATAL_PRICE) = ""
   End If
   
   pData(GCOL.C_REMARK) = txtRemark.Text
   
   LastRowIndex = grdData.row
   
   Call mCArray.Remove(LastRowIndex)
   Call mCArray.Add(pData)
   Call mCArray.MoveRow(LastRowIndex, mCArray.ItemCount)
   
   mCGridEx.Rebind
   
UpdateGridData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateGridData")
   Err.Raise gErrhandler.LastErrNo, "UpdateGridData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateDetailData(VALIDATE_INSERT) Then GoTo BEFORE_EXIT
   If Not InsertGridData Then GoTo BEFORE_EXIT
   
   grdData.row = grdData.ItemCount
   
   Call ClearDetail
   
   optAdjustTypeR.value = True
   Call SetRecUI
   
   If txtMakeCode.Visible And txtMakeCode.Enabled Then
      mLock.UnlockUI
      txtMakeCode.SetFocus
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

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle

   If grdData.ItemCount = 0 Then
      Call ClearDetail
      iDMode = Initial
   Else
      iDMode = Ready
      grdData.row = 1
      Call FillData
   End If
   
   Call SetDetailMode(iDMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------------ CONTROL EVENT --------------------------------------

Private Sub cmdDocDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDocDate)
   If mskDocDate.Visible And mskDocDate.Enabled Then
      mskDocDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdjustDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskAdjustDate)
   If mskAdjustDate.Visible And mskAdjustDate.Enabled Then
      mskAdjustDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdjustDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   OnSearchDocNo

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindDocNo_Click")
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

   OnSearchDocNo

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


Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskAdjustDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskAdjustDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskAdjustDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskAdjustDate_Change()
On Error GoTo ErrHandle

   If Not AccValidate_Date(mskAdjustDate.Text, lblAdjustDate.Caption, True, True, False) Then
      GoTo BEFORE_EXIT
   End If
   
   txtBudgetYear.Text = GetBudgetYear(mskAdjustDate.Text)
   txtPeriod.Text = GetPeriod(mskAdjustDate.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskAdjustDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetRecUI(Optional justColor As Boolean)
On Error GoTo ErrHandle

   If Not justColor Then
      If txtMatName.id <> "" Then
         txtMakeCode.Enabled = False
         txtMakeCode.Locked = True
         cmdFineMake.Enabled = False
      Else
         txtMakeCode.Enabled = True
         txtMakeCode.Locked = False
         cmdFineMake.Enabled = True
      End If

      txtPrice.Enabled = True
   End If
   
   lblMatMake.ForeColor = CONST_TEXT_BLACK
   lblPrice.ForeColor = CONST_TEXT_BLACK
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetRecUI")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetPayUI(Optional justColor As Boolean)
On Error GoTo ErrHandle

   If Not justColor Then
      If txtMatName.id = "" Then
         txtMakeCode.Text = ""
         txtMakeCode.id = ""
         txtMakeName.Text = ""
      End If
      txtPrice.Text = ""

      txtMakeCode.Enabled = False
      txtMakeCode.Locked = True
      cmdFineMake.Enabled = False
      txtPrice.Enabled = False
   End If
   
   lblMatMake.ForeColor = CONST_TEXT_BLACK
   lblPrice.ForeColor = CONST_TEXT_BLACK
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMake")
   Err.Raise gErrhandler.LastErrNo, "ClearMake", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mskOrgCode.tag = ""
   mClsOrg.Org_ID = ""
   txtOrgName.Text = ""
   
   Call ClearScreen
      
   iMode = Initial
   iDMode = Initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode, True)
   Call SetDetailMode(iDMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskOrgCode)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(mClsOrg, mskOrgCode) Then
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName.Text = mClsOrg.Org_Name
   
BEFORE_EXIT:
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

Private Sub optAdjustTypeP_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   If Not optAdjustTypeP.Enabled Then GoTo BEFORE_EXIT
   
   txtPrice.Enabled = Not optAdjustTypeP.value
   
   SetPayUI
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optAdjustTypeP_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optAdjustTypeR_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   If Not optAdjustTypeR.Enabled Then GoTo BEFORE_EXIT
   txtPrice.Enabled = optAdjustTypeR.value
   
   SetRecUI
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optAdjustTypeR_Click")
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

   Call OnDocNoChange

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

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True, mClsOrg) Then
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim(txtDocNo.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblDocNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   
   'Call ClearScreen(True)
   
   If Not GetData Then
      txtDocNo.Text = ""
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call SetModeAfterGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillMat(pCOfficeMat As clsOfficeMat)
On Error GoTo ErrHandle

   txtMatCode.Text = pCOfficeMat.P_OFFICE_MAT_CODE
   txtMatCode.id = pCOfficeMat.P_OFFICE_MAT_ID
   txtMatName.Text = pCOfficeMat.P_OFFICE_MAT_NAME
   txtMatName.id = pCOfficeMat.P_OFFICE_MAT_MAKE_ID
   If pCOfficeMat.P_OFFICE_MAT_MAKE_ID <> "" Then
      txtMakeCode.Text = pCOfficeMat.P_OFFICE_MAT_MAKE_CODE
      txtMakeCode.id = pCOfficeMat.P_OFFICE_MAT_MAKE_ID
      txtMakeName.Text = pCOfficeMat.P_OFFICE_MAT_MAKE_NAME
   End If
   txtTypeCode.Text = pCOfficeMat.P_OFFICE_MAT_TYPE_CODE
   txtTypeName.Text = pCOfficeMat.P_OFFICE_MAT_TYPE_NAME
   txtMatSize.Text = pCOfficeMat.P_OFFICE_MAT_SIZE
   txtUnit.Text = pCOfficeMat.P_UNIT_SHORT_NAME
   txtTotStock.Text = IIf(pCOfficeMat.P_AVAILABLE_STOCK = "", "0", pCOfficeMat.P_AVAILABLE_STOCK)
   
   If pCOfficeMat.P_OFFICE_MAT_MAKE_ID <> "" Or optAdjustTypeP.value Then
      txtMakeCode.Enabled = False
      txtMakeCode.Locked = True
      cmdFineMake.Enabled = False
   Else
      txtMakeCode.Enabled = True
      txtMakeCode.Locked = False
      cmdFineMake.Enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillMat")
   Err.Raise gErrhandler.LastErrNo, "FillMat", gErrhandler.LastErrMsg
End Sub

Private Sub ClearMat()
On Error GoTo ErrHandle

   Set mCOfficeMat = New clsOfficeMat

   txtMatName.Text = ""
   txtMatCode.id = ""
   If txtMatName.id <> "" Then
      txtMatName.id = ""
      txtMakeCode.Text = ""
      txtMakeCode.id = ""
      txtMakeName.Text = ""
   End If
   txtTypeCode.Text = ""
   txtTypeName.Text = ""
   txtMatSize.Text = ""
   txtUnit.Text = ""
   txtTotStock.Text = ""
   txtTotStockAf.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMat")
   Err.Raise gErrhandler.LastErrNo, "ClearMat", gErrhandler.LastErrMsg
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle

   txtMakeName.Text = ""
   txtMakeCode.id = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtMakeCode.Text, lblMatMake.Caption, 1, 5, True, False) Then
      mLock.UnlockUI
      If txtMakeCode.Enabled And txtMakeCode.Visible Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOfficeMatMake(txtMakeCode, txtMakeName) Then
      mLock.UnlockUI
      If txtMakeCode.Enabled And txtMakeCode.Visible Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearMat
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMatCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not KeyAscii = vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtMatCode.Text, lblMatCode.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtMatCode.Enabled And txtMatCode.Visible Then
         txtMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOfficeMat(txtMatCode, txtMatName, mCOfficeMat) Then
      mLock.UnlockUI
      If txtMatCode.Enabled And txtMatCode.Visible Then
         txtMatCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call FillMat(mCOfficeMat)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMatCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'--------------------------------------- FORM EVENT --------------------------------------

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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
   mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   Set mCOfficeMat = New clsOfficeMat
   
   If mClsOrg Is Nothing Then
      Set mClsOrg = New clsOrg
   End If
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdFindDocNo.tag = "SEARCH"
   
   cmdConfirm.tag = "CONFIRM"
   cmdCancelConfirm.tag = "CANCEL_CONFIRM"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   mBlnSearchOrg = CheckHavePermission(ADJ_OBJ_CODE, ADJ_SERVICE_CODE_SEARCH_ORG)
   
   If Not m_FLAG Then
      Call SetDefaultUserOrg(mskOrgCode, txtOrgName, mClsOrg)
   End If
   
   lblStatus.Caption = ""
   
   iMode = Initial
   iDMode = Initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDMode)
   
   mskOrgCode.Enabled = mBlnSearchOrg
   cmdOrg.Enabled = mBlnSearchOrg
   
   SendKeys "{TAB}"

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

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mCOfficeMat = Nothing
   Set mClsOrg = Nothing
   
   Set mLock = Nothing
   Set frmEMSSA19 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

Private Sub DoExit()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub txtPrice_Change()
On Error GoTo ErrHandle

   If Not Trim$(txtPrice.Text) = "" And Not Trim$(txtQuantity.Text) = "" Then
      txtTotalPrice.Text = val(UnFormat_Number(txtPrice.Text)) * val(UnFormat_Number(txtQuantity.Text))
   Else
      txtTotalPrice.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Trim$(txtPrice.Text) = "" And Not Trim$(txtQuantity.Text) = "" Then
      txtTotalPrice.Text = val(UnFormat_Number(txtPrice.Text)) * val(UnFormat_Number(txtQuantity.Text))
   Else
      txtTotalPrice.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub SetModeAfterGetData(Optional ByVal pBlnFillData As Boolean = True)
On Error GoTo ErrHandle
   
   If pBlnFillData Then
      Call FillData
   End If
   
   iMode = Ready
   iDMode = Initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDMode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeFromOtherForm")
   Err.Raise gErrhandler.LastErrNo, "SetModeFromOtherForm", gErrhandler.LastErrMsg
End Sub
