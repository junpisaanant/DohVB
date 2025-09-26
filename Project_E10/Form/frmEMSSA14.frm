VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA14 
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
   Begin VB.CommandButton cmdPrintGFMIS 
      Caption         =   "พิมพ์แนบ GFMIS"
      Height          =   375
      Left            =   6665
      TabIndex        =   27
      Top             =   6660
      Width           =   1420
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5335
      TabIndex        =   26
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4005
      TabIndex        =   25
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9040
      TabIndex        =   28
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2675
      TabIndex        =   24
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1345
      TabIndex        =   23
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   15
      TabIndex        =   22
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10370
      TabIndex        =   29
      Top             =   6660
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   15
      TabIndex        =   13
      Top             =   0
      Width           =   11655
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1500
         Index           =   3
         Left            =   120
         TabIndex        =   53
         Top             =   960
         Width           =   11460
         Begin EMS.SmartTextBox txtRemark1 
            Height          =   315
            Left            =   615
            TabIndex        =   14
            Top             =   255
            Width           =   4500
            _ExtentX        =   7938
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
            Left            =   615
            TabIndex        =   15
            Top             =   630
            Width           =   4500
            _ExtentX        =   7938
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
            Left            =   615
            TabIndex        =   16
            Top             =   1020
            Width           =   4500
            _ExtentX        =   7938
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
            Left            =   5580
            TabIndex        =   17
            Top             =   255
            Width           =   4500
            _ExtentX        =   7938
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
         Begin EMS.SmartTextBox txtRemark5 
            Height          =   715
            Left            =   5580
            TabIndex        =   104
            Top             =   630
            Width           =   4500
            _ExtentX        =   7938
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2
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
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "5"
            Height          =   195
            Left            =   5400
            TabIndex        =   105
            Top             =   630
            Width           =   90
         End
         Begin VB.Label lblRemark1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            Height          =   195
            Left            =   450
            TabIndex        =   57
            Top             =   255
            Width           =   75
         End
         Begin VB.Label lblRemark2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            Height          =   195
            Left            =   435
            TabIndex        =   56
            Top             =   630
            Width           =   90
         End
         Begin VB.Label lblRemark3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            Height          =   195
            Left            =   435
            TabIndex        =   55
            Top             =   1005
            Width           =   90
         End
         Begin VB.Label lblRemark4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            Height          =   195
            Left            =   5400
            TabIndex        =   54
            Top             =   255
            Width           =   90
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1500
         Index           =   2
         Left            =   120
         TabIndex        =   50
         Top             =   960
         Width           =   11460
         Begin EMS.SmartTextBox txtDesc1 
            Height          =   315
            Left            =   1100
            TabIndex        =   10
            Top             =   250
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
         Begin EMS.SmartTextBox txtDesc2 
            Height          =   315
            Left            =   1100
            TabIndex        =   11
            Top             =   625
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
         Begin VB.Label lblDesc2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            Height          =   195
            Left            =   915
            TabIndex        =   52
            Top             =   630
            Width           =   90
         End
         Begin VB.Label lblDesc1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            Height          =   195
            Left            =   930
            TabIndex        =   51
            Top             =   255
            Width           =   75
         End
      End
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   405
         Left            =   120
         TabIndex        =   87
         Top             =   6150
         Width           =   11400
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   510
            TabIndex        =   88
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtCreateDatetime 
            Height          =   315
            Left            =   3360
            TabIndex        =   89
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
            Left            =   6330
            TabIndex        =   90
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtUpdateDatetime 
            Height          =   315
            Left            =   9450
            TabIndex        =   91
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   30
            TabIndex        =   95
            Top             =   60
            Width           =   435
         End
         Begin VB.Label lblCreateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2670
            TabIndex        =   94
            Top             =   60
            Width           =   645
         End
         Begin VB.Label lblUpdateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8490
            TabIndex        =   93
            Top             =   60
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5610
            TabIndex        =   92
            Top             =   60
            Width           =   675
         End
      End
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   120
         TabIndex        =   37
         Top             =   585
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
      Begin VB.CommandButton cmdF128No 
         Caption         =   "..."
         Height          =   315
         Left            =   3700
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   210
         Width           =   375
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายการสั่งซื้อ / สั่งจ้าง"
         Height          =   3705
         Left            =   120
         TabIndex        =   33
         Top             =   2460
         Width           =   11460
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10025
            TabIndex        =   70
            Top             =   3225
            Width           =   1300
         End
         Begin VB.CommandButton cmdOfficeMatMake 
            Caption         =   "..."
            Height          =   315
            Left            =   1790
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   2850
            Width           =   375
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2475
            Left            =   150
            TabIndex        =   21
            Top             =   270
            Width           =   11205
            _ExtentX        =   19764
            _ExtentY        =   4366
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
            FormatStyle(1)  =   "frmEMSSA14.frx":0000
            FormatStyle(2)  =   "frmEMSSA14.frx":015C
            FormatStyle(3)  =   "frmEMSSA14.frx":020C
            FormatStyle(4)  =   "frmEMSSA14.frx":02C0
            FormatStyle(5)  =   "frmEMSSA14.frx":0398
            FormatStyle(6)  =   "frmEMSSA14.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA14.frx":0530
         End
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   5580
            TabIndex        =   71
            TabStop         =   0   'False
            Top             =   2850
            Width           =   630
            _ExtentX        =   1111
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
         Begin EMS.SmartTextBox txtPrice 
            Height          =   315
            Left            =   7440
            TabIndex        =   73
            Top             =   3225
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999.99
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
         Begin EMS.SmartTextBox txtTotalPrice 
            Height          =   315
            Left            =   8670
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   3225
            Width           =   1245
            _ExtentX        =   2196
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
         Begin EMS.SmartTextBox txtOfficeMatName 
            Height          =   315
            Left            =   2220
            TabIndex        =   75
            TabStop         =   0   'False
            Top             =   3225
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
         Begin EMS.SmartTextBox txtOfficeMatMakeCode 
            Height          =   315
            Left            =   1100
            TabIndex        =   76
            Top             =   2850
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtOfficeMatMakeName 
            Height          =   315
            Left            =   2190
            TabIndex        =   77
            TabStop         =   0   'False
            Top             =   2850
            Width           =   2735
            _ExtentX        =   4815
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
         Begin EMS.SmartTextBox txtOfficeMatCode 
            Height          =   315
            Left            =   1080
            TabIndex        =   78
            TabStop         =   0   'False
            Top             =   3225
            Width           =   1095
            _ExtentX        =   1931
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
         Begin EMS.SmartTextBox txtTotalAmount 
            Height          =   315
            Left            =   10025
            TabIndex        =   79
            TabStop         =   0   'False
            Top             =   2850
            Width           =   1300
            _ExtentX        =   2302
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
         Begin EMS.SmartTextBox txtTotalAmountNoVat 
            Height          =   315
            Left            =   7440
            TabIndex        =   80
            TabStop         =   0   'False
            Top             =   2850
            Width           =   1395
            _ExtentX        =   2461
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
         Begin EMS.SmartTextBox txtMadeIn 
            Height          =   315
            Left            =   5580
            TabIndex        =   72
            Top             =   3225
            Width           =   1125
            _ExtentX        =   1984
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
         Begin VB.Label lblMadeIn 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "ผลิตในประเทศ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4455
            TabIndex        =   97
            Top             =   3285
            Width           =   1080
         End
         Begin VB.Label lblPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   $"frmEMSSA14.frx":0708
            ForeColor       =   &H00FF0000&
            Height          =   390
            Left            =   6720
            TabIndex        =   86
            Top             =   3187
            Width           =   660
         End
         Begin VB.Label lblQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5040
            TabIndex        =   85
            Top             =   2910
            Width           =   495
         End
         Begin VB.Label lblOfficeMat 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   90
            TabIndex        =   84
            Top             =   3285
            Width           =   960
         End
         Begin VB.Label lblOfficeMatMake 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   465
            TabIndex        =   83
            Top             =   2910
            Width           =   585
         End
         Begin VB.Label lblTotalAmount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมราคาจริง"
            Height          =   195
            Left            =   9060
            TabIndex        =   82
            Top             =   2910
            Width           =   885
         End
         Begin VB.Label lblTotalAmountNoVat 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาสินค้า"
            Height          =   195
            Left            =   6645
            TabIndex        =   81
            Top             =   2910
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   6405
         Style           =   1  'Graphical
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   210
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF128No 
         Height          =   315
         Left            =   1770
         TabIndex        =   0
         Top             =   210
         Width           =   1900
         _ExtentX        =   3360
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
      Begin EMS.SmartTextBox txtRefDocNo 
         Height          =   315
         Left            =   8100
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   210
         Width           =   3315
         _ExtentX        =   5847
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   5370
         TabIndex        =   1
         Top             =   210
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtVatType 
         Height          =   315
         Left            =   8100
         TabIndex        =   64
         TabStop         =   0   'False
         Top             =   585
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.SmartTextBox txtVatRate 
         Height          =   315
         Left            =   10635
         TabIndex        =   61
         TabStop         =   0   'False
         Top             =   585
         Width           =   360
         _ExtentX        =   635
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
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1500
         Index           =   1
         Left            =   120
         TabIndex        =   44
         Top             =   960
         Width           =   11460
         Begin VB.ComboBox cboConsignPeriodType 
            Height          =   315
            Left            =   1800
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   625
            Width           =   1095
         End
         Begin EMS.SmartTextBox txtConsignLoc 
            Height          =   315
            Left            =   1350
            TabIndex        =   4
            Top             =   255
            Width           =   7800
            _ExtentX        =   13758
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
         Begin EMS.SmartTextBox txtConsignPeriod 
            Height          =   315
            Left            =   1350
            TabIndex        =   5
            Top             =   630
            Width           =   375
            _ExtentX        =   661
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
         Begin EMS.SmartTextBox txtFinePercentBuy 
            Height          =   315
            Left            =   2685
            TabIndex        =   7
            Top             =   1005
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtFinePerDay 
            Height          =   315
            Left            =   5040
            TabIndex        =   8
            Top             =   1005
            Width           =   1215
            _ExtentX        =   2143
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
         Begin EMS.SmartTextBox txtFinePercentHire 
            Height          =   315
            Left            =   7840
            TabIndex        =   9
            Top             =   1005
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   6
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
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ของค่างาน ที่ยังไม่ได้รับมอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8520
            TabIndex        =   100
            Top             =   1005
            Width           =   1920
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ของค่างาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6360
            TabIndex        =   99
            Top             =   1005
            Width           =   705
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6600
            TabIndex        =   98
            Top             =   1005
            Width           =   45
         End
         Begin VB.Label lblFine 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อัตราค่าปรับ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   60
            Top             =   1005
            Width           =   885
         End
         Begin VB.Label lblFinePercentBuy 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "การซื้อ ในอัตราร้อยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1095
            TabIndex        =   49
            Top             =   1005
            Width           =   1530
         End
         Begin VB.Label lblFinePerDay 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "การจ้าง ในอัตราร้อยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3420
            TabIndex        =   48
            Top             =   1005
            Width           =   1575
         End
         Begin VB.Label lblFinePercentHire 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "/  ร้อยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7155
            TabIndex        =   47
            Top             =   1005
            Width           =   615
         End
         Begin VB.Label lblConsignPeriod 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ระยะเวลาส่งมอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   135
            TabIndex        =   46
            Top             =   630
            Width           =   1140
         End
         Begin VB.Label lblConsignLoc 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานที่ส่งมอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   315
            TabIndex        =   45
            Top             =   255
            Width           =   960
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1500
         Index           =   0
         Left            =   120
         TabIndex        =   38
         Top             =   960
         Width           =   11460
         Begin VB.Frame Frame2 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลือกแบบฟอร์ม"
            Height          =   1140
            Left            =   9120
            TabIndex        =   101
            Top             =   180
            Width           =   2200
            Begin VB.CommandButton cmdSearchF101 
               Caption         =   "พ. 1-01"
               Height          =   375
               Left            =   250
               TabIndex        =   103
               Top             =   210
               Width           =   1755
            End
            Begin VB.CommandButton cmdSearchF122 
               Caption         =   "พ. 1-22"
               Height          =   375
               Left            =   250
               TabIndex        =   102
               Top             =   660
               Width           =   1755
            End
         End
         Begin VB.CommandButton cmdSupplier 
            Caption         =   "..."
            Height          =   315
            Left            =   2145
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   250
            Width           =   375
         End
         Begin EMS.SmartTextBox txtSupplierCode 
            Height          =   315
            Left            =   1440
            TabIndex        =   2
            Top             =   255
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
         Begin EMS.SmartTextBox txtAddress 
            Height          =   315
            Left            =   1440
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   630
            Width           =   7515
            _ExtentX        =   13256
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
            Left            =   5670
            TabIndex        =   3
            Top             =   1005
            Width           =   3285
            _ExtentX        =   5794
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtSupplierName 
            Height          =   315
            Left            =   2550
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   255
            Width           =   6405
            _ExtentX        =   11298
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
         Begin EMS.ComboSelect cboAuthName 
            Height          =   315
            Left            =   1440
            TabIndex        =   96
            Top             =   1005
            Width           =   3300
            _ExtentX        =   5821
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
         Begin VB.Label lblAuthPos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4980
            TabIndex        =   43
            Top             =   1005
            Width           =   600
         End
         Begin VB.Label lblAddress 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1050
            TabIndex        =   42
            Top             =   630
            Width           =   300
         End
         Begin VB.Label lblSupplier 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1170
            TabIndex        =   40
            Top             =   255
            Width           =   180
         End
         Begin VB.Label lblAuthName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กรมทางหลวงโดย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   39
            Top             =   1005
            Width           =   1200
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1500
         Index           =   4
         Left            =   120
         TabIndex        =   65
         Top             =   960
         Width           =   11460
         Begin EMS.SmartTextBox txtGFMISAccName 
            Height          =   315
            Left            =   1290
            TabIndex        =   19
            Top             =   625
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
            Top             =   1000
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
            Top             =   240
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
         Begin VB.Label lblGFMISAccNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเลขบัญชี"
            Height          =   195
            Left            =   225
            TabIndex        =   68
            Top             =   240
            Width           =   990
         End
         Begin VB.Label lblGFMISBankName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ชื่อธนาคาร"
            Height          =   195
            Left            =   450
            TabIndex        =   67
            Top             =   1005
            Width           =   750
         End
         Begin VB.Label lblGFMISAccName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ชื่อบัญชี"
            Height          =   195
            Left            =   675
            TabIndex        =   66
            Top             =   625
            Width           =   540
         End
      End
      Begin VB.Label lblVatRate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "%"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   11040
         TabIndex        =   63
         Top             =   645
         Width           =   120
      End
      Begin VB.Label lblVatType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ภาษี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7740
         TabIndex        =   62
         Top             =   645
         Width           =   300
      End
      Begin VB.Label lblRefF101No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างถึง"
         Height          =   195
         Left            =   7605
         TabIndex        =   34
         Top             =   270
         Width           =   420
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   4980
         TabIndex        =   32
         Top             =   270
         Width           =   315
      End
      Begin VB.Label lblF128No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบสั่งซื้อ / สั่งจ้างเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   180
         TabIndex        =   30
         Top             =   270
         Width           =   1485
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10370
      TabIndex        =   36
      Top             =   6660
      Width           =   1300
   End
End
Attribute VB_Name = "frmEMSSA14"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA14"
Private Const SCREEN_ID = "EMSSA14"
Private Const TITLE_NAME = "การสั่งซื้อ / สั่งจ้าง (พ.1-28)"

Public Event UnloadForm()

Private Enum GCOL
   C_SEQUENCE
   C_QUANTITY
   C_UNIT_SHORT_NAME
   C_OFFICE_MAT_MAKE_CODE
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_MADE_IN
   C_Price
   C_TOTAL_PRICE
   C_OFFICE_MAT_ID
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_MAKE_NAME
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_CAN_EDIT_MAKE
   C_COUNT
End Enum

Private Const TAB_MAIN_NAME As String = "สั่งซื้อ/สั่งจ้าง"
Private Const TAB_AGREEMENT_NAME As String = "ข้อตกลง"
Private Const TAB_DESCRIPTION_NAME As String = "รายละเอียด"
Private Const TAB_REMARK_NAME As String = "หมายเหตุ"
Private Const TAB_GFMIS_NAME As String = "GFMIS"
Private Const DEFAULT_MADE_IN As String = "ไทย"

Private Const CBO_CONSIGN_PERIOD_TYPE_W As Integer = 0
Private Const CBO_CONSIGN_PERIOD_TYPE_N As Integer = 1

Private Const CA_TAB_MAIN As Integer = 0
Private Const CA_TAB_AGREEMENT As Integer = 1
Private Const CA_TAB_DESCRIPTION As Integer = 2
Private Const CA_TAB_REMARK As Integer = 3
Private Const CA_TAB_GFMIS As Integer = 4

Private Const CA_F128_DATE As Integer = 0

Private Const FIELD_F128_NO As String = "F128_NO"

Private mcArray As CgrdArray
Private mCGridEx As CGridEX

Private mMainMode As Enum_ScrMode
Private bMachineDo As Boolean

Private mF128ID As String
Private mF128No As String
Private mF122ID As String
Private mPROCURE_METHOD As String
Private mF101ID As String
Private m_FLAG As Boolean
Private mClsSupp As clsSupplier
Private mVatType As String
Private mDocStatus As String


'###############################################
'##                                              Property                                                    ##
'###############################################
Public Property Let P_FLAG(pFlag As Boolean)
On Error GoTo ErrHandle

   m_FLAG = pFlag
   If m_FLAG = True Then
         mMainMode = Add
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
      
         If txtF128No.Enabled And txtF128No.Visible Then
            txtF128No.SetFocus
         End If
   End If
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_FLAG")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_F101_ID(P_F101_ID As String)
On Error GoTo ErrHandle

   bMachineDo = True
   mF101ID = P_F101_ID
   
   bMachineDo = False

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_F101_ID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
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
   
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
    If m_FLAG Then
      mMainMode = Add
      Call SetMode(Me, mMainMode)
      Call SetLocalMode

      If txtF128No.Enabled And txtF128No.Visible Then
         txtF128No.SetFocus
      End If
      
   Else
      mMainMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Set mLock = Nothing
   Set mcArray = Nothing
   Set mCGridEx = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearData
   Call SetSmartTab(CA_TAB_MAIN)
   
   mMainMode = Add
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtF128No.Enabled And txtF128No.Visible Then
      txtF128No.SetFocus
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mMainMode = Edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtF128No.Enabled And txtF128No.Visible Then
      txtF128No.SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ExecuteData(EX_DELETE) Then
      GoTo BEFORE_EXIT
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call SearchClick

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim mVSP As SVSP
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRptEMSFA05
   
   ' New Select Print Date
   Dim frm605p As frmEMSS605p
   Set frm605p = New frmEMSS605p
   frm605p.Show vbModal
   
   If Not frm605p.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRptEMSFA05
   Load frmPrev
   Set clsRpt.P_VSP = frmPrev.mSVSP
   clsRpt.P_F128_ID = mF128ID
   clsRpt.P_PRINT_DATE = frm605p.P_PRINT_DATE
   
   If Not clsRpt.Preview Then
      GoTo BEFORE_EXIT
   End If
   
   Call Openform_Child(frmPrev, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mVSP Is Nothing Then Set mVSP = Nothing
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

Private Sub cmdPrintGFMIS_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frmPrint As frmEMSSA52
   Dim mVSP As SVSP
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRptEMSFA05_1

   Set frmPrint = New frmEMSSA52
   frmPrint.P_F128_ID = mF128ID
   frmPrint.Show vbModal

   If Not frmPrint.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If

   Set frmPrev = New frmPreview
   
   If frmPrint.P_SAVE_FILE = True Then
      frmPrev.mSVSP.SaveFile = True
      frmPrev.mSVSP.filename = frmPrint.P_FILE_NAME
      Call frmPrev.mSVSP.OpenSaveFile
   Else
      frmPrev.mSVSP.SaveFile = False
   End If

   Load frmPrev

   Set clsRpt = New clsRptEMSFA05_1
   Set clsRpt.P_VSP = frmPrev.mSVSP
   clsRpt.P_F128_ID = mF128ID

   If Not clsRpt.Preview Then
      GoTo BEFORE_EXIT
   End If

   Call Openform_Child(frmPrev, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPrint Is Nothing Then Unload frmPrint: Set frmPrint = Nothing
   If Not mVSP Is Nothing Then Set mVSP = Nothing
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintGFMIS_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearchF101_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim frmSearchF101 As frmEMSSA45
   
   Set frmSearchF101 = New frmEMSSA45
   frmSearchF101.P_FLAG_FOR_F128 = True
   frmSearchF101.Show vbModal
   
   If Not frmSearchF101.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   mF101ID = frmSearchF101.P_F101_ID
   mPROCURE_METHOD = PROCURE_METHOD_DEAL
   
   If Not GetF101 Then
      GoTo BEFORE_EXIT
   End If
   
   Call FillDetail
   Call SetLocalMode

BEFORE_EXIT:
   If Not frmSearchF101 Is Nothing Then Unload frmSearchF101: Set frmSearchF101 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchF101_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearchF122_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frmFindF122 As frmEMSSA53
   Set frmFindF122 = New frmEMSSA53

   frmFindF122.lFLAG_FOR_F128 = True
   frmFindF122.Show vbModal
   
   If frmFindF122.DialogResult = vbCancel Then
      GoTo BEFORE_EXIT
   End If
   
   mF122ID = frmFindF122.gF122_ID
   mF101ID = frmFindF122.gF101_ID
   mPROCURE_METHOD = PROCURE_METHOD_QUATATION
   
   If Not GetF122 Then GoTo BEFORE_EXIT
   Call FillDetail
   
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchF122_Click")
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
   
   Select Case mMainMode
      Case Add
         If Not ExecuteData(EX_INSERT) Then
            GoTo BEFORE_EXIT
         End If
         
      Case Edit
         If Not ExecuteData(EX_UPDATE) Then
            GoTo BEFORE_EXIT
         End If
         
   End Select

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
   
   Select Case mMainMode
      Case Add
         Call ClearData
         
         mMainMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
         m_FLAG = False
         
      Case Edit
         txtF128No.Text = mF128No
         Call ClearData(True)
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
   End Select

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
On Error GoTo ErrHandle
   
   RaiseEvent UnloadForm
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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
   
   If Not ValidateDetailData Then
      GoTo BEFORE_EXIT
   End If
   
   mcArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_ID) = txtOfficeMatMakeCode.id
   mcArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_CODE) = txtOfficeMatMakeCode.Text
   mcArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_NAME) = txtOfficeMatMakeName.Text
   mcArray(grdData.row, GCOL.C_Price) = txtPrice.Text
   mcArray(grdData.row, GCOL.C_MADE_IN) = txtMadeIn.Text
   mcArray(grdData.row, GCOL.C_TOTAL_PRICE) = Format_Number(CDbl(txtPrice.Text) * CDbl(txtQuantity.Text))
   
   mCGridEx.RefreshRowIndex (grdData.row)
   
   Call FillDetail
   Call CalculateTotalAmount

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

Private Sub cmdF128No_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call SearchClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF128No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled And mskDate(Index).Visible Then
      mskDate(Index).SetFocus
   End If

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

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   
   If Not OnCmdSupplierClick(gUser.ORG_ID, txtSupplierCode, txtSupplierName, mClsSupp) Then
      GoTo BEFORE_EXIT
   End If
   
   txtAddress.Text = mClsSupp.P_FULL_ADDRESS
   
   txtGFMISAccNo.Text = mClsSupp.P_GFMIS_BOOK_NO
   txtGFMISAccName.Text = mClsSupp.P_GFMIS_BOOK_NAME
   txtGFMISBankName.Text = mClsSupp.P_GFMIS_BANK_NAME

   mLock.UnlockUI
   If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
      txtSupplierCode.SetFocus
   End If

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

Private Sub cmdOfficeMatMake_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim frmMake As frmEMSSA06

   Set frmMake = New frmEMSSA06
   frmMake.Show vbModal
   
   If Not frmMake.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtOfficeMatMakeCode.Text = frmMake.P_MAT_MAKE_CODE
   txtOfficeMatMakeCode.id = frmMake.P_MAT_MAKE_ID
   txtOfficeMatMakeName.Text = frmMake.P_MAT_MAKE_NAME

BEFORE_EXIT:
   If Not frmMake Is Nothing Then Unload frmMake: Set frmMake = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOfficeMatMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboAuthName_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtAuthPos.Text = cboAuthName.Position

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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtAuthPos.Text = cboAuthName.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboAuthName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call FillDetail
   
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

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetSmartTab(Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128No_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData(True)
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF128No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF128No.Text, lblF128No.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtF128No.Enabled And txtF128No.Visible Then
         txtF128No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_MAIN)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF128No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfficeMatMakeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtOfficeMatMakeCode.id = ""
   txtOfficeMatMakeName.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfficeMatMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOfficeMatMakeCode.Text, lblOfficeMatMake.Caption, 1, 5, True, False) Then
      mLock.UnlockUI
      If txtOfficeMatMakeCode.Enabled And txtOfficeMatMakeCode.Visible Then
         txtOfficeMatMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOfficeMatMake(txtOfficeMatMakeCode, txtOfficeMatMakeName) Then
      mLock.UnlockUI
      If txtOfficeMatMakeCode.Enabled And txtOfficeMatMakeCode.Visible Then
         txtOfficeMatMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call CalculatePrice
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtSupplierCode.id = ""
   txtSupplierName.Text = ""
   txtAddress.Text = ""
   
   txtGFMISAccName.Text = ""
   txtGFMISAccNo.Text = ""
   txtGFMISBankName.Text = ""
   
   Set mClsSupp = New clsSupplier

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSupplierCode.Text, "ผู้จำหน่าย", 4, 4, True) Then
      mLock.UnlockUI
      If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Set mClsSupp = New clsSupplier
   If Not GetSupplier(gUser.ORG_ID, txtSupplierCode, txtSupplierName, mClsSupp) Then
      mLock.UnlockUI
      If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtAddress.Text = mClsSupp.P_FULL_ADDRESS
   
   txtGFMISAccNo.Text = mClsSupp.P_GFMIS_BOOK_NO
   txtGFMISAccName.Text = mClsSupp.P_GFMIS_BOOK_NAME
   txtGFMISBankName.Text = mClsSupp.P_GFMIS_BANK_NAME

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


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mcArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 8, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 22, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลิตในประเทศ", 11, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 12, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา (รวม)", 13, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CAN_EDIT_MAKE", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mcArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mcArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboAuthName.Clone = gCboOfficer
   cboAuthName.LockLevel = cbsOffice
   
   txtConsignPeriod.InputStyle = eNumberHasComma
   txtFinePercentBuy.InputStyle = eCurrency
   txtFinePerDay.InputStyle = eCurrency
   txtFinePercentHire.InputStyle = eCurrency
   txtPrice.InputStyle = eCurrency
   
   txtVatRate.alignment = vbRightJustify
   txtQuantity.alignment = vbRightJustify
   txtTotalAmountNoVat.alignment = vbRightJustify
   txtTotalAmount.alignment = vbRightJustify
   txtPrice.alignment = vbRightJustify
   txtTotalPrice.alignment = vbRightJustify
   
   txtF128No.MaxLength = 20
   txtSupplierCode.MaxLength = 4
   txtAuthPos.MaxLength = 100
   txtConsignLoc.MaxLength = 100
   txtDesc1.MaxLength = 50
   txtDesc2.MaxLength = 50
   txtRemark1.MaxLength = 60
   txtRemark2.MaxLength = 60
   txtRemark3.MaxLength = 60
   txtRemark4.MaxLength = 60
   txtRemark5.MaxLength = 250
   txtGFMISAccNo.MaxLength = 20
   txtGFMISAccName.MaxLength = 250
   txtGFMISBankName.MaxLength = 250
   txtOfficeMatMakeCode.MaxLength = 5
   txtMadeIn.MaxLength = 100
   
   txtConsignPeriod.MaxValue = 999
   txtFinePercentBuy.MaxValue = 999.99
   txtFinePerDay.MaxValue = 9999999999999.99
   txtFinePercentHire.MaxValue = 999.99
   txtPrice.MaxValue = 9999999999999.99
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   txtF128No.tabIndex = Index
   Index = Index + 1
   cmdF128No.tabIndex = Index
   Index = Index + 1
   mskDate(CA_F128_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F128_DATE).tabIndex = Index
   Index = Index + 1
   txtRefDocNo.tabIndex = Index
   Index = Index + 1
   txtVatType.tabIndex = Index
   Index = Index + 1
   txtVatRate.tabIndex = Index
   Index = Index + 1
   SmartTab.tabIndex = Index
   Index = Index + 1
   txtSupplierCode.tabIndex = Index
   Index = Index + 1
   cmdSupplier.tabIndex = Index
   Index = Index + 1
   txtSupplierName.tabIndex = Index
   Index = Index + 1
   txtAddress.tabIndex = Index
   Index = Index + 1
   cboAuthName.tabIndex = Index
   Index = Index + 1
   txtAuthPos.tabIndex = Index
   Index = Index + 1
   cmdSearchF101.tabIndex = Index
   Index = Index + 1
   cmdSearchF122.tabIndex = Index
   Index = Index + 1
   txtConsignLoc.tabIndex = Index
   Index = Index + 1
   txtConsignPeriod.tabIndex = Index
   Index = Index + 1
   cboConsignPeriodType.tabIndex = Index
   Index = Index + 1
   txtFinePercentBuy.tabIndex = Index
   Index = Index + 1
   txtFinePerDay.tabIndex = Index
   Index = Index + 1
   txtFinePercentHire.tabIndex = Index
   Index = Index + 1
   txtDesc1.tabIndex = Index
   Index = Index + 1
   txtDesc2.tabIndex = Index
   Index = Index + 1
   txtRemark1.tabIndex = Index
   Index = Index + 1
   txtRemark2.tabIndex = Index
   Index = Index + 1
   txtRemark3.tabIndex = Index
   Index = Index + 1
   txtRemark4.tabIndex = Index
   Index = Index + 1
   txtRemark5.tabIndex = Index
   Index = Index + 1
   txtGFMISAccNo.tabIndex = Index
   Index = Index + 1
   txtGFMISAccName.tabIndex = Index
   Index = Index + 1
   txtGFMISBankName.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   txtOfficeMatMakeCode.tabIndex = Index
   Index = Index + 1
   cmdOfficeMatMake.tabIndex = Index
   Index = Index + 1
   txtOfficeMatMakeName.tabIndex = Index
   Index = Index + 1
   txtQuantity.tabIndex = Index
   Index = Index + 1
   txtTotalAmountNoVat.tabIndex = Index
   Index = Index + 1
   txtTotalAmount.tabIndex = Index
   Index = Index + 1
   txtOfficeMatCode.tabIndex = Index
   Index = Index + 1
   txtOfficeMatName.tabIndex = Index
   Index = Index + 1
   txtMadeIn.tabIndex = Index
   Index = Index + 1
   txtPrice.tabIndex = Index
   Index = Index + 1
   txtTotalPrice.tabIndex = Index
   Index = Index + 1
   cmdEditDetail.tabIndex = Index
   Index = Index + 1
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   cmdPrintGFMIS.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdF128No.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdPrintGFMIS.tag = "PRINT_GFMIS"
   Call InitForm_Style(Me)
   
   SmartTab.AddMenu TAB_MAIN_NAME
   SmartTab.AddMenu TAB_AGREEMENT_NAME
   SmartTab.AddMenu TAB_DESCRIPTION_NAME
   SmartTab.AddMenu TAB_REMARK_NAME
   SmartTab.AddMenu TAB_GFMIS_NAME
   SmartTab.ShowMenu
   Call SetSmartTab(CA_TAB_MAIN)
   
   cboConsignPeriodType.Clear
   cboConsignPeriodType.AddItem CONSIGN_PERIOD_TYPE_W_DESC
   cboConsignPeriodType.AddItem CONSIGN_PERIOD_TYPE_N_DESC
   cboConsignPeriodType.listindex = -1
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData(Optional ByVal pClearOption As Boolean = False)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If pClearOption Then
            If obj.Name <> txtF128No.Name Then
               obj.Text = ""
               obj.tag = ""
               obj.id = ""
            End If
         Else
            obj.Text = ""
            obj.tag = ""
            obj.id = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
         obj.tag = ""
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   
   mF101ID = ""
   mF122ID = ""
   
   mcArray.Clear
   mCGridEx.Rebind
   
   mVatType = ""
   Set mClsSupp = New clsSupplier

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailData()
On Error GoTo ErrHandle
   
   txtOfficeMatMakeCode.Text = ""
   txtOfficeMatMakeCode.id = ""
   txtOfficeMatMakeName.Text = ""
   txtQuantity.Text = ""
   txtTotalAmountNoVat.Text = ""
   txtTotalAmount.Text = ""
   txtOfficeMatCode.Text = ""
   txtOfficeMatName.Text = ""
   txtPrice.Text = ""
   txtMadeIn.Text = ""
   txtTotalPrice.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailData")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailData", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtOfficeMatMakeCode.Text = mcArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_CODE)
   txtOfficeMatMakeCode.id = mcArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_ID)
   txtOfficeMatMakeName.Text = mcArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_NAME)
   txtOfficeMatCode.Text = mcArray(grdData.row, GCOL.C_OFFICE_MAT_CODE)
   txtOfficeMatCode.id = mcArray(grdData.row, GCOL.C_OFFICE_MAT_ID)
   txtOfficeMatName.Text = mcArray(grdData.row, GCOL.C_OFFICE_MAT_NAME)
   txtQuantity.Text = mcArray(grdData.row, GCOL.C_QUANTITY)
   txtPrice.Text = mcArray(grdData.row, GCOL.C_Price)
   txtMadeIn.Text = mcArray(grdData.row, GCOL.C_MADE_IN)
   txtTotalPrice.Text = mcArray(grdData.row, GCOL.C_TOTAL_PRICE)
   
   If (mMainMode = Add Or mMainMode = Edit) Then
      If mcArray(grdData.row, GCOL.C_CAN_EDIT_MAKE) = "N" Then
         txtOfficeMatMakeCode.Locked = True
         cmdOfficeMatMake.Enabled = False
      Else
         txtOfficeMatMakeCode.Locked = False
         cmdOfficeMatMake.Enabled = True
      End If
      cmdEditDetail.Enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetSmartTab(Index As Integer)
On Error GoTo ErrHandle
   
   SmartTab.Click_Tab (Index)
   
   Select Case Index
      Case CA_TAB_MAIN
         fraTab(CA_TAB_MAIN).Visible = True
         fraTab(CA_TAB_AGREEMENT).Visible = False
         fraTab(CA_TAB_DESCRIPTION).Visible = False
         fraTab(CA_TAB_REMARK).Visible = False
         fraTab(CA_TAB_GFMIS).Visible = False
         
      Case CA_TAB_AGREEMENT
         fraTab(CA_TAB_MAIN).Visible = False
         fraTab(CA_TAB_AGREEMENT).Visible = True
         fraTab(CA_TAB_DESCRIPTION).Visible = False
         fraTab(CA_TAB_REMARK).Visible = False
         fraTab(CA_TAB_GFMIS).Visible = False
         
      Case CA_TAB_DESCRIPTION
         fraTab(CA_TAB_MAIN).Visible = False
         fraTab(CA_TAB_AGREEMENT).Visible = False
         fraTab(CA_TAB_DESCRIPTION).Visible = True
         fraTab(CA_TAB_REMARK).Visible = False
         fraTab(CA_TAB_GFMIS).Visible = False
         
      Case CA_TAB_REMARK
         fraTab(CA_TAB_MAIN).Visible = False
         fraTab(CA_TAB_AGREEMENT).Visible = False
         fraTab(CA_TAB_DESCRIPTION).Visible = False
         fraTab(CA_TAB_REMARK).Visible = True
         fraTab(CA_TAB_GFMIS).Visible = False
         
      Case CA_TAB_GFMIS
         fraTab(CA_TAB_MAIN).Visible = False
         fraTab(CA_TAB_AGREEMENT).Visible = False
         fraTab(CA_TAB_DESCRIPTION).Visible = False
         fraTab(CA_TAB_REMARK).Visible = False
         fraTab(CA_TAB_GFMIS).Visible = True
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSmartTab")
   Err.Raise gErrhandler.LastErrNo, "SetSmartTab", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   Select Case mMainMode
      ' INITIAL
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF128No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         lblF128No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F128_DATE).ForeColor = CONST_TEXT_BLACK
         lblSupplier.ForeColor = CONST_TEXT_BLACK
         lblAuthName.ForeColor = CONST_TEXT_BLACK
         lblAuthPos.ForeColor = CONST_TEXT_BLACK
         lblConsignLoc.ForeColor = CONST_TEXT_BLACK
         lblConsignPeriod.ForeColor = CONST_TEXT_BLACK
         lblFine.ForeColor = CONST_TEXT_BLACK
         lblFinePercentBuy.ForeColor = CONST_TEXT_BLACK
         lblFinePerDay.ForeColor = CONST_TEXT_BLACK
         lblFinePercentHire.ForeColor = CONST_TEXT_BLACK
         lblOfficeMatMake.ForeColor = CONST_TEXT_BLACK
         lblPrice.ForeColor = CONST_TEXT_BLACK
         
         txtF128No.Locked = False
         grdData.Enabled = True
         cmdPrintGFMIS.Visible = False
         cmdSearchF101.Enabled = False
         cmdSearchF122.Enabled = False
         
         
      ' READY
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF128No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         lblF128No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F128_DATE).ForeColor = CONST_TEXT_BLACK
         lblSupplier.ForeColor = CONST_TEXT_BLACK
         lblAuthName.ForeColor = CONST_TEXT_BLACK
         lblAuthPos.ForeColor = CONST_TEXT_BLACK
         lblConsignLoc.ForeColor = CONST_TEXT_BLACK
         lblConsignPeriod.ForeColor = CONST_TEXT_BLACK
         lblFine.ForeColor = CONST_TEXT_BLACK
         lblFinePercentBuy.ForeColor = CONST_TEXT_BLACK
         lblFinePerDay.ForeColor = CONST_TEXT_BLACK
         lblFinePercentHire.ForeColor = CONST_TEXT_BLACK
         lblOfficeMatMake.ForeColor = CONST_TEXT_BLACK
         lblPrice.ForeColor = CONST_TEXT_BLACK
         
         txtF128No.Locked = False
         grdData.Enabled = True
         
         Select Case mDocStatus
            Case E10_DOC_STATUS_NO
               ' Do Nothing
            Case E10_DOC_STATUS_YES
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
         End Select
         
         cmdPrintGFMIS.Visible = True
         cmdPrintGFMIS.Enabled = cBoolTag(cmdPrintGFMIS.tag)
         cmdSearchF101.Enabled = False
         cmdSearchF122.Enabled = False
         
      ' ADD
      Case Add
         lblF128No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F128_DATE).ForeColor = CONST_TEXT_BLUE
         lblSupplier.ForeColor = CONST_TEXT_BLUE
         lblAuthName.ForeColor = CONST_TEXT_BLUE
         lblAuthPos.ForeColor = CONST_TEXT_BLUE
         lblConsignLoc.ForeColor = CONST_TEXT_BLUE
         lblConsignPeriod.ForeColor = CONST_TEXT_BLUE
         lblFine.ForeColor = CONST_TEXT_BLUE

'         Select Case mPROCURE_METHOD
'            Case PROCURE_METHOD_DEAL, PROCURE_METHOD_SPECIFY
               lblFinePercentBuy.ForeColor = CONST_TEXT_BLUE
               lblFinePerDay.ForeColor = CONST_TEXT_BLACK
               lblFinePercentHire.ForeColor = CONST_TEXT_BLACK
'            Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
'               lblFinePercentBuy.ForeColor = CONST_TEXT_BLACK
'               lblFinePerDay.ForeColor = CONST_TEXT_BLUE
'               lblFinePercentHire.ForeColor = CONST_TEXT_BLUE
'         End Select

         If mcArray.ItemCount = 0 Then
            lblOfficeMatMake.ForeColor = CONST_TEXT_BLACK
            lblPrice.ForeColor = CONST_TEXT_BLACK
         Else
            lblOfficeMatMake.ForeColor = CONST_TEXT_BLACK
            lblPrice.ForeColor = CONST_TEXT_BLUE
         End If
         
         txtF128No.Locked = False
         cmdF128No.Enabled = False
         mskDate(CA_F128_DATE).Enabled = True
         cmdDate(CA_F128_DATE).Enabled = True
         
         txtSupplierCode.Locked = False
         cmdSupplier.Enabled = True
         cboAuthName.Enabled = True
         txtAuthPos.Locked = False
         
         txtConsignLoc.Locked = False
         txtConsignPeriod.Locked = False
         cboConsignPeriodType.Enabled = True

'         Select Case mPROCURE_METHOD
'            Case PROCURE_METHOD_DEAL, PROCURE_METHOD_SPECIFY
               txtFinePercentBuy.Locked = False
               txtFinePerDay.Locked = True
               txtFinePercentHire.Locked = True
'            Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
'               txtFinePercentBuy.Locked = True
'               txtFinePerDay.Locked = False
'               txtFinePercentHire.Locked = False
'         End Select

         txtDesc1.Locked = False
         txtDesc2.Locked = False
         
         txtRemark1.Locked = False
         txtRemark2.Locked = False
         txtRemark3.Locked = False
         txtRemark4.Locked = False
         txtRemark5.Locked = False
         
         txtGFMISAccNo.Locked = False
         txtGFMISAccName.Locked = False
         txtGFMISBankName.Locked = False
         
         If mcArray.ItemCount = 0 Then
            grdData.Enabled = True
            txtOfficeMatMakeCode.Locked = True
            cmdOfficeMatMake.Enabled = False
            txtPrice.Locked = True
            txtMadeIn.Locked = True
            cmdEditDetail.Enabled = False
         Else
            grdData.Enabled = True
            If mcArray(grdData.row, GCOL.C_CAN_EDIT_MAKE) = "N" Then
               txtOfficeMatMakeCode.Locked = True
               cmdOfficeMatMake.Enabled = False
            Else
               txtOfficeMatMakeCode.Locked = False
               cmdOfficeMatMake.Enabled = True
            End If
            txtMadeIn.Locked = False
            If Len(mF122ID) > 0 Then
               txtPrice.Locked = True
            Else
               txtPrice.Locked = False
            End If
            cmdEditDetail.Enabled = True
         End If
         
         cmdPrintGFMIS.Visible = False
         cmdSearchF101.Enabled = True
         cmdSearchF122.Enabled = True

         Select Case mPROCURE_METHOD
            Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
               txtSupplierCode.Locked = True
               cmdSupplier.Enabled = False
         End Select

      ' EDIT
      Case Edit
         lblF128No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F128_DATE).ForeColor = CONST_TEXT_BLUE
         lblSupplier.ForeColor = CONST_TEXT_BLUE
         lblAuthName.ForeColor = CONST_TEXT_BLUE
         lblAuthPos.ForeColor = CONST_TEXT_BLUE
         lblConsignLoc.ForeColor = CONST_TEXT_BLUE
         lblConsignPeriod.ForeColor = CONST_TEXT_BLUE
         lblFine.ForeColor = CONST_TEXT_BLUE

'         Select Case mPROCURE_METHOD
'            Case PROCURE_METHOD_DEAL, PROCURE_METHOD_SPECIFY
               lblFinePercentBuy.ForeColor = CONST_TEXT_BLUE
               lblFinePerDay.ForeColor = CONST_TEXT_BLACK
               lblFinePercentHire.ForeColor = CONST_TEXT_BLACK
'            Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
'               lblFinePercentBuy.ForeColor = CONST_TEXT_BLACK
'               lblFinePerDay.ForeColor = CONST_TEXT_BLUE
'               lblFinePercentHire.ForeColor = CONST_TEXT_BLUE
'         End Select

         If mcArray.ItemCount = 0 Then
            lblOfficeMatMake.ForeColor = CONST_TEXT_BLACK
            lblPrice.ForeColor = CONST_TEXT_BLACK
         Else
            lblOfficeMatMake.ForeColor = CONST_TEXT_BLACK
            lblPrice.ForeColor = CONST_TEXT_BLUE
         End If
         
         txtF128No.Locked = False
         cmdF128No.Enabled = False
         mskDate(CA_F128_DATE).Enabled = True
         cmdDate(CA_F128_DATE).Enabled = True
         
         txtSupplierCode.Locked = False
         cmdSupplier.Enabled = True
         cboAuthName.Enabled = True
         txtAuthPos.Locked = False
         
         txtConsignLoc.Locked = False
         txtConsignPeriod.Locked = False
         cboConsignPeriodType.Enabled = True

'         Select Case mPROCURE_METHOD
'            Case PROCURE_METHOD_DEAL, PROCURE_METHOD_SPECIFY
               txtFinePercentBuy.Locked = False
               txtFinePerDay.Locked = True
               txtFinePercentHire.Locked = True
'            Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
'               txtFinePercentBuy.Locked = True
'               txtFinePerDay.Locked = False
'               txtFinePercentHire.Locked = False
'         End Select

         txtDesc1.Locked = False
         txtDesc2.Locked = False
         
         txtRemark1.Locked = False
         txtRemark2.Locked = False
         txtRemark3.Locked = False
         txtRemark4.Locked = False
         txtRemark5.Locked = False
         
         txtGFMISAccNo.Locked = False
         txtGFMISAccName.Locked = False
         txtGFMISBankName.Locked = False
         
         If mcArray.ItemCount = 0 Then
            grdData.Enabled = True
            txtOfficeMatMakeCode.Locked = True
            cmdOfficeMatMake.Enabled = False
            txtPrice.Locked = True
            txtMadeIn.Locked = True
            cmdEditDetail.Enabled = False
         Else
            grdData.Enabled = True
            If mcArray(grdData.row, GCOL.C_CAN_EDIT_MAKE) = "N" Then
               txtOfficeMatMakeCode.Locked = True
               cmdOfficeMatMake.Enabled = False
            Else
               txtOfficeMatMakeCode.Locked = False
               cmdOfficeMatMake.Enabled = True
            End If
            txtMadeIn.Locked = False
            If Len(mF122ID) > 0 Then
               txtPrice.Locked = True
            Else
               txtPrice.Locked = False
            End If
            cmdEditDetail.Enabled = True
         End If
         
         cmdPrintGFMIS.Visible = False

         Select Case mPROCURE_METHOD
            Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
                  txtSupplierCode.Locked = True
                  cmdSupplier.Enabled = False
         End Select

   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SearchClick()
On Error GoTo ErrHandle
   
   Dim frmSearch As frmEMSSA46
   
   Set frmSearch = New frmEMSSA46
   frmSearch.Show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtF128No.Text = frmSearch.P_F128_NO
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_MAIN)
   
BEFORE_EXIT:
   If Not frmSearch Is Nothing Then Unload frmSearch: Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub CalculatePrice()
On Error GoTo ErrHandle
   
   If Len(txtPrice.Text) = 0 Or Len(txtQuantity.Text) = 0 Then
      txtTotalPrice.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtTotalPrice.Text = Format_Number(CDbl(txtPrice.Text) * CDbl(txtQuantity.Text))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateQuotationPrice")
   Err.Raise gErrhandler.LastErrNo, "CalculateQuotationPrice", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateTotalAmount()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim dblAmount As Double
   Dim dblVatRate As Double
   
   If mcArray.ItemCount = 0 Then
      Call ClearDetailData
      GoTo BEFORE_EXIT
   End If
   
   dblVatRate = CDbl(txtVatRate.Text)
   
   dblAmount = 0
   For i = 1 To mcArray.ItemCount
      dblAmount = dblAmount + CDbl(mcArray(i, GCOL.C_TOTAL_PRICE))
   Next i
   
   Select Case mVatType
      Case VAT_TYPE_INCLUDE_VAT
         txtTotalAmount.Text = Format_Number(CStr(dblAmount))
         txtTotalAmountNoVat.Text = Format_Number((dblAmount * 100 / (100 + dblVatRate)))
      Case VAT_TYPE_EXCLUDE_VAT
         txtTotalAmount.Text = Format_Number(dblAmount + (dblAmount * (dblVatRate / 100)))
         txtTotalAmountNoVat.Text = Format_Number(dblAmount)
      Case VAT_TYPE_NO_VAT
         txtTotalAmount.Text = Format_Number(dblAmount)
         txtTotalAmountNoVat.Text = Format_Number(dblAmount)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotalAmount")
   Err.Raise gErrhandler.LastErrNo, "CalculateTotalAmount", gErrhandler.LastErrMsg
End Sub

Private Function EncodeConsignPeriodType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_CONSIGN_PERIOD_TYPE_W
         EncodeConsignPeriodType = CONSIGN_PERIOD_TYPE_W
      Case CBO_CONSIGN_PERIOD_TYPE_N
         EncodeConsignPeriodType = CONSIGN_PERIOD_TYPE_N
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeConsignPeriodType")
   Err.Raise gErrhandler.LastErrNo, "EncodeConsignPeriodType", gErrhandler.LastErrMsg
End Function

Private Function DecodeVatType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case VAT_TYPE_INCLUDE_VAT
         DecodeVatType = VAT_TYPE_INCLUDE_VAT_DESC
      Case VAT_TYPE_EXCLUDE_VAT
         DecodeVatType = VAT_TYPE_EXCLUDE_VAT_DESC
      Case VAT_TYPE_NO_VAT
         DecodeVatType = VAT_TYPE_NO_VAT_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeVatType")
   Err.Raise gErrhandler.LastErrNo, "DecodeVatType", gErrhandler.LastErrMsg
End Function

Private Function DecodeConsignPeriodType(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case CONSIGN_PERIOD_TYPE_W
         DecodeConsignPeriodType = CBO_CONSIGN_PERIOD_TYPE_W
      Case CONSIGN_PERIOD_TYPE_N
         DecodeConsignPeriodType = CBO_CONSIGN_PERIOD_TYPE_N
      Case Else
         DecodeConsignPeriodType = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeConsignPeriodType")
   Err.Raise gErrhandler.LastErrNo, "DecodeConsignPeriodType", gErrhandler.LastErrMsg
End Function

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim clsValidateOfficer As clsValidateCboOfficer
   
   ValidateMainData = False
   
   If Not AccValidate_Lengh(txtF128No.Text, lblF128No.Caption, 1, 20, True, True) Then
      mLock.UnlockUI
      If txtF128No.Enabled And txtF128No.Visible Then
         txtF128No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_F128_DATE).Text, lblDate(CA_F128_DATE).Caption, True, True) Then
      mLock.UnlockUI
      If mskDate(CA_F128_DATE).Enabled And mskDate(CA_F128_DATE).Visible Then
         mskDate(CA_F128_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ' DETAIL
   If mcArray.ItemCount = 0 Then
      MsgBox GetMsg(Reguire_OptionButton, "ใบขอซื้อขอจ้าง"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdSearchF101.Enabled And cmdSearchF101.Visible Then
         cmdSearchF101.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ' TAB สั่งซื้อ/สั่งจ้าง
   If Not AccValidate_Lengh(txtSupplierCode.Text, "รหัสผู้จำหน่าย", 4, 4, True, False) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Len(txtSupplierCode.id) = 0 Then
         If Not GetSupplier(gUser.ORG_ID, txtSupplierCode, txtSupplierName) Then
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_MAIN)
            If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
               txtSupplierCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not AccValidate_Lengh(cboAuthName.Text, lblAuthName.Caption, 1, 100, True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If cboAuthName.Enabled And cboAuthName.Visible Then
         cboAuthName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtAuthPos.Text, lblAuthPos.Caption, 1, 100, True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If txtAuthPos.Enabled And txtAuthPos.Visible Then
         txtAuthPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ' TAB ข้อตกลง
   If Not AccValidate_Lengh(txtConsignLoc.Text, lblConsignLoc.Caption, 1, 100, True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_AGREEMENT)
      If txtConsignLoc.Enabled And txtConsignLoc.Visible Then
         txtConsignLoc.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtConsignPeriod.Text, lblConsignPeriod.Caption, True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_AGREEMENT)
      If txtConsignPeriod.Enabled And txtConsignPeriod.Visible Then
         txtConsignPeriod.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboConsignPeriodType.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, "ประเภทวันของระยะเวลาส่งมอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_AGREEMENT)
      If cboConsignPeriodType.Enabled And cboConsignPeriodType.Visible Then
         cboConsignPeriodType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

'   Select Case mPROCURE_METHOD
'      Case PROCURE_METHOD_DEAL, PROCURE_METHOD_SPECIFY
         If Not AccValidate_Number(txtFinePercentBuy.Text, "อัตราค่าปรับการซื้อ ในอัตราร้อยละ", True, True) Then
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_AGREEMENT)
            If txtFinePercentBuy.Enabled And txtFinePercentBuy.Visible Then
               txtFinePercentBuy.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
'      Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
'         If Not AccValidate_Number(txtFinePerDay.Text, "อัตราค่าปรับการจ้าง ในอัตราร้อยละ", True, True) Then
'            mLock.UnlockUI
'            Call SetSmartTab(CA_TAB_AGREEMENT)
'            With txtFinePerDay
'              If .Visible And .Enabled Then .SetFocus
'            End With
'            GoTo BEFORE_EXIT
'         End If
'         If Not AccValidate_Number(txtFinePercentHire.Text, "/", True, True) Then
'            mLock.UnlockUI
'            Call SetSmartTab(CA_TAB_AGREEMENT)
'            With txtFinePercentHire
'              If .Visible And .Enabled Then .SetFocus
'            End With
'            GoTo BEFORE_EXIT
'         End If
'   End Select

   ' TAB รายละเอียด
   If Not AccValidate_Lengh(txtDesc1.Text, "รายละเอียด บรรทัดที่ 1", 1, 50, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_DESCRIPTION)
      If txtDesc1.Enabled And txtDesc1.Visible Then
         txtDesc1.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtDesc2.Text, "รายละเอียด บรรทัดที่ 2", 1, 50, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_DESCRIPTION)
      If txtDesc2.Enabled And txtDesc2.Visible Then
         txtDesc2.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ' TAB หมายเหตุ
   If Not AccValidate_Lengh(txtRemark1.Text, "หมายเหตุ บรรทัดที่ 1", 1, 60, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark1.Enabled And txtRemark1.Visible Then
         txtRemark1.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark2.Text, "หมายเหตุ บรรทัดที่ 2", 1, 60, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark2.Enabled And txtRemark2.Visible Then
         txtRemark2.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark3.Text, "หมายเหตุ บรรทัดที่ 3", 1, 60, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark3.Enabled And txtRemark3.Visible Then
         txtRemark3.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark4.Text, "หมายเหตุ บรรที่ 4", 1, 60, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark4.Enabled And txtRemark4.Visible Then
         txtRemark4.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark5.Text, "หมายเหตุ บรรที่ 5", 1, 250, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark5.Enabled And txtRemark5.Visible Then
         txtRemark5.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'TAB GFMIS
   If Not AccValidate_Lengh(txtGFMISAccNo.Text, lblGFMISAccNo.Caption, 1, 20, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_GFMIS)
      If txtGFMISAccNo.Enabled And txtGFMISAccNo.Visible Then
         txtGFMISAccNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtGFMISAccName.Text, lblGFMISAccName.Caption, 1, 250, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_GFMIS)
      If txtGFMISAccName.Enabled And txtGFMISAccName.Visible Then
         txtGFMISAccName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtGFMISBankName.Text, lblGFMISBankName.Caption, 1, 250, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_GFMIS)
      If txtGFMISBankName.Enabled And txtGFMISBankName.Visible Then
         txtGFMISBankName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   ' DETAIL ยี่ห้อและราคาจริง
''   For i = 1 To mCArray.ItemCount
''      If Len(mCArray(i, GCOL.C_OFFICE_MAT_MAKE_ID)) = 0 Then
''         MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อให้ครบทุกรายการ"), vbExclamation, MSG_TITLE_EXCLAMATION
''         mLock.UnlockUI
''         grdData.row = i
''         If txtOfficeMatMakeCode.Enabled And txtOfficeMatMakeCode.Visible Then
''            txtOfficeMatMakeCode.SetFocus
''         End If
''         GoTo BEFORE_EXIT
''      End If
''   Next i
   
   Set clsValidateOfficer = New clsValidateCboOfficer
   Call clsValidateOfficer.AddCombo(cboAuthName)
   If Not clsValidateOfficer.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailData() As Boolean
On Error GoTo ErrHandle
   
   ValidateDetailData = False

   If Len(txtOfficeMatMakeCode.id) = 0 Then
      If txtOfficeMatMakeCode.Text <> "" Then
         If Not GetOfficeMatMake(txtOfficeMatMakeCode, txtOfficeMatMakeName) Then
            mLock.UnlockUI
            If txtOfficeMatMakeCode.Enabled And txtOfficeMatMakeCode.Visible Then
               txtOfficeMatMakeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If txtOfficeMatMakeCode.Text = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblOfficeMatMake.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtOfficeMatMakeCode.Visible = True And txtOfficeMatMakeCode.Enabled = True Then
            txtOfficeMatMakeCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   
   If Not AccValidate_Number(txtPrice.Text, "ราคาจริง", True, True) Then
      mLock.UnlockUI
      If txtPrice.Enabled And txtPrice.Visible Then
         txtPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateDetailData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailData")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   LoadData = False
   
   If Not GetF128 Then
      mLock.UnlockUI
      If txtF128No.Enabled And txtF128No.Visible Then
         txtF128No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call FillDetail
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ExecuteData(ByVal pExecuteMode As Enum_ExecuteMode) As Boolean
On Error GoTo ErrHandle
   
   ExecuteData = False
   
   Select Case pExecuteMode
      Case EX_INSERT
         If Not ValidateMainData Then
            GoTo BEFORE_EXIT
         End If
         
         If Not InsertF128 Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_UPDATE
         If Not ValidateMainData Then
            GoTo BEFORE_EXIT
         End If
         
         If Not UpdateF128 Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_DELETE
         If MsgBox(GetMsg(Delete_Data_Confirm, "ใบสั่งซื้อ / สั่งจ้าง"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not DeleteF128 Then
            GoTo BEFORE_EXIT
         End If
         
         Call ClearData
         
         mMainMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
   End Select
   
   ExecuteData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExecuteData")
   Err.Raise gErrhandler.LastErrNo, "ExecuteData", gErrhandler.LastErrMsg
End Function

Public Function GetF122() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim i As Long
   
   Dim clsPipe As clsPipeData
   Dim pData() As String
   
   Dim strOrgID As String
   
   mcArray.Clear
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   strOrgID = gUser.ORG_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "F122_ID", mF122ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E10_GetF122_R", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mF122ID = SASDGetValue(gSaSc, lngSout, "F122_ID")
   mF101ID = SASDGetValue(gSaSc, lngSout, "F101_ID")
   mPROCURE_METHOD = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD")
   txtRefDocNo.Text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   mVatType = SASDGetValue(gSaSc, lngSout, "VAT_TYPE")
   txtVatType.Text = DecodeVatType(mVatType)
   txtVatRate.Text = SASDGetValue(gSaSc, lngSout, "VAT_RATE")
   
   txtConsignPeriod.Text = SASDGetValue(gSaSc, lngSout, "EXPECT_DATE")
   cboConsignPeriodType.listindex = DecodeConsignPeriodType(SASDGetValue(gSaSc, lngSout, "EXPECT_DATE_TYPE"))
   
   txtTotalAmountNoVat.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT_NOVAT"))
   txtTotalAmount.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT"))
   
   txtSupplierCode.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_CODE")
   txtSupplierCode.id = SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID")
   txtSupplierName.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME")
   txtAddress.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_ADDRESS")
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   ReDim pData(GCOL.C_COUNT) As String
   Set clsPipe = New clsPipeData
   With clsPipe
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_SEQUENCE, "F122_ORDER_NO")
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_Price, "NEGO_PRICE")
      
      For i = 1 To lngRowCount
      
         pData(GCOL.C_SEQUENCE) = .GetValue(GCOL.C_SEQUENCE)
         pData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         pData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         pData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         pData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         pData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         pData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         pData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         pData(GCOL.C_Price) = Format_Number(.GetValue(GCOL.C_Price))
         pData(GCOL.C_TOTAL_PRICE) = Format_Number(CDbl(pData(GCOL.C_Price)) * CDbl(pData(GCOL.C_QUANTITY)))
         
         pData(GCOL.C_MADE_IN) = DEFAULT_MADE_IN
         If Trim$(pData(GCOL.C_OFFICE_MAT_MAKE_ID)) <> "" Then
            pData(GCOL.C_CAN_EDIT_MAKE) = "N"
         Else
            pData(GCOL.C_CAN_EDIT_MAKE) = "Y"
         End If
      
         mcArray.Add pData
      Next i
   
   End With
   
   mCGridEx.Rebind
   
   GetF122 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GefF122")
   Err.Raise gErrhandler.LastErrNo, "GefF122", gErrhandler.LastErrMsg
End Function

Public Function GetF101() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   
   Dim strOrgID As String
   Dim strF101ID As String
   
   GetF101 = False
   
   strServiceName = "E10_GetF101"
   
   mcArray.Clear
   mCGridEx.Rebind
   Call ClearDetailData

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF101ID = mF101ID
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", strF101ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mF101ID = SASDGetValue(gSaSc, lngSout, "F101_ID")
   txtRefDocNo.Text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   mPROCURE_METHOD = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD")
   mVatType = SASDGetValue(gSaSc, lngSout, "VAT_TYPE")
   txtVatType.Text = DecodeVatType(mVatType)
   txtVatRate.Text = SASDGetValue(gSaSc, lngSout, "VAT_RATE")
   
   txtConsignPeriod.Text = SASDGetValue(gSaSc, lngSout, "EXPECT_DATE")
   cboConsignPeriodType.listindex = DecodeConsignPeriodType(SASDGetValue(gSaSc, lngSout, "EXPECT_DATE_TYPE"))
   
   txtTotalAmountNoVat.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT_NOVAT"))
   txtTotalAmount.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT"))
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_SEQUENCE, "F101_ORDER_N")
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_Price, "QUOTATION_PRICE")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = .GetValue(GCOL.C_SEQUENCE)
         strData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         strData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         strData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         strData(GCOL.C_Price) = Format_Number(.GetValue(GCOL.C_Price))
         strData(GCOL.C_TOTAL_PRICE) = Format_Number(CDbl(strData(GCOL.C_Price)) * CDbl(strData(GCOL.C_QUANTITY)))
         
         strData(GCOL.C_MADE_IN) = DEFAULT_MADE_IN
         If Trim$(strData(GCOL.C_OFFICE_MAT_MAKE_ID)) <> "" Then
            strData(GCOL.C_CAN_EDIT_MAKE) = "N"
         Else
            strData(GCOL.C_CAN_EDIT_MAKE) = "Y"
         End If
         
         If Not mcArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   GetF101 = True
   
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetF101")
   Err.Raise gErrhandler.LastErrNo, "GetF101", gErrhandler.LastErrMsg
End Function

Private Function GetF128() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   Dim strSupPrvName As String
   
   Dim strOrgID As String
   Dim strF128No As String
   
   GetF128 = False
   
   strServiceName = "E10_GetF128"
   
   mcArray.Clear
   mCGridEx.Rebind
   Call ClearDetailData

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF128No = txtF128No.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_NO", strF128No) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   Set mClsSupp = New clsSupplier
   
   txtF128No.Text = SASDGetValue(gSaSc, lngSout, "F128_NO")
   mF128No = txtF128No.Text
   mF128ID = SASDGetValue(gSaSc, lngSout, "F128_ID")
   mskDate(CA_F128_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F128_DATE"))
   mF101ID = SASDGetValue(gSaSc, lngSout, "F101_ID")
   mF122ID = SASDGetValue(gSaSc, lngSout, "F122_ID")
   mPROCURE_METHOD = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD")
   txtRefDocNo.Text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   mVatType = SASDGetValue(gSaSc, lngSout, "VAT_TYPE")
   txtVatType.Text = DecodeVatType(mVatType)
   txtVatRate.Text = SASDGetValue(gSaSc, lngSout, "VAT_RATE")
   
   txtSupplierCode.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_CODE")
   txtSupplierCode.id = SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID")
   txtSupplierName.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME")
   strSupPrvName = SASDGetValue(gSaSc, lngSout, "SUPPLIER_PROVINCE")
   txtAddress.Text = SASDGetValue(gSaSc, lngSout, "ADDRESS") & CStr(IIf(strSupPrvName <> "", " " & strSupPrvName, ""))
   cboAuthName.Text = SASDGetValue(gSaSc, lngSout, "AUTH_NAME")
   txtAuthPos.Text = SASDGetValue(gSaSc, lngSout, "AUTH_POS")
   
   txtConsignLoc.Text = SASDGetValue(gSaSc, lngSout, "CONSIGN_LOC")
   txtConsignPeriod.Text = SASDGetValue(gSaSc, lngSout, "CONSIGN_PERIOD")
   cboConsignPeriodType.listindex = DecodeConsignPeriodType(SASDGetValue(gSaSc, lngSout, "CONSIGN_PERIOD_TYPE"))

'   Select Case mPROCURE_METHOD
'      Case PROCURE_METHOD_DEAL, PROCURE_METHOD_SPECIFY
         txtFinePercentBuy.Text = SASDGetValue(gSaSc, lngSout, "FINE_PERCENT")
         txtFinePerDay.Text = ""
         txtFinePercentHire.Text = ""
'      Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
'         txtFinePercentBuy.Text = ""
'         txtFinePercentHire.Text = SASDGetValue(gSaSc, lngSout, "FINE_PERCENT")
'         txtFinePerDay.Text = SASDGetValue(gSaSc, lngSout, "FINE_PERDAY")
'   End Select

   txtDesc1.Text = SASDGetValue(gSaSc, lngSout, "DESC1")
   txtDesc2.Text = SASDGetValue(gSaSc, lngSout, "DESC2")
   
   txtRemark1.Text = SASDGetValue(gSaSc, lngSout, "REMARK1")
   txtRemark2.Text = SASDGetValue(gSaSc, lngSout, "REMARK2")
   txtRemark3.Text = SASDGetValue(gSaSc, lngSout, "REMARK3")
   txtRemark4.Text = SASDGetValue(gSaSc, lngSout, "REMARK4")
   txtRemark5.Text = SASDGetValue(gSaSc, lngSout, "REMARK5")
   
   txtGFMISAccNo.Text = SASDGetValue(gSaSc, lngSout, "GFMIS_ACC_NO")
   txtGFMISAccName.Text = SASDGetValue(gSaSc, lngSout, "GFMIS_ACC_NAME")
   txtGFMISBankName.Text = SASDGetValue(gSaSc, lngSout, "GFMIS_BANK_NAME")
   
   txtTotalAmountNoVat.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT_NOVAT"))
   txtTotalAmount.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT"))
   
   mDocStatus = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_SEQUENCE, "F128_ORDER_N")
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_Price, "PRICE")
      Call .SetValue(GCOL.C_MADE_IN, "MADE_IN")
      Call .SetValue(GCOL.C_CAN_EDIT_MAKE, "CAN_EDIT_MAKE")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = .GetValue(GCOL.C_SEQUENCE)
         strData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         strData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         strData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         strData(GCOL.C_Price) = Format_Number(.GetValue(GCOL.C_Price))
         strData(GCOL.C_TOTAL_PRICE) = Format_Number(CDbl(strData(GCOL.C_Price)) * CDbl(strData(GCOL.C_QUANTITY)))
         strData(GCOL.C_MADE_IN) = .GetValue(GCOL.C_MADE_IN)
         strData(GCOL.C_CAN_EDIT_MAKE) = .GetValue(GCOL.C_CAN_EDIT_MAKE)
         
         If Not mcArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   GetF128 = True
   
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetF128")
   Err.Raise gErrhandler.LastErrNo, "GetF128", gErrhandler.LastErrMsg
End Function

Private Function InsertF128() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strTmp As String
   
   Dim strF101ID As String
   Dim strF122ID As String
   Dim strPROCURE_METHOD As String
   Dim strOrgID As String
   Dim strF128No As String
   Dim strF128Date As String
   Dim strBudgetYear As String
   Dim strSupplierID As String
   Dim strAuthName As String
   Dim strAuthPos As String
   Dim strConsignLoc As String
   Dim strConsignPeriod As String
   Dim strConsignPeriodType As String
   Dim strFinePercent As String
   Dim strFinePerDay As String
   Dim strDesc1 As String
   Dim strDesc2 As String
   Dim strRemark1 As String
   Dim strRemark2 As String
   Dim strRemark3 As String
   Dim strRemark4 As String
   Dim strRemark5 As String
   Dim strGFMISAccNo As String
   Dim strGFMISAccName As String
   Dim strGFMISBankName As String
   Dim strVatAmount As String
   Dim strTotalAmountNoVat As String
   Dim strTotalAmount As String
   
   Dim strRowCount As String
   Dim strOfficeMatID As String
   Dim strF128OrderNo As String
   Dim strOfficeMatMakeID As String
   Dim strUnitID As String
   Dim strQuantity As String
   Dim strPrice As String
   Dim strMadeIn As String
   
   InsertF128 = False
   
   strServiceName = "E10_InsF128"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF101ID = mF101ID
   strF122ID = mF122ID
   strPROCURE_METHOD = mPROCURE_METHOD
   strOrgID = gUser.ORG_ID
   strF128No = Trim$(txtF128No.Text)
   strF128Date = DateDMY2YMD(mskDate(CA_F128_DATE).Text)
   strBudgetYear = GetBudgetYear(mskDate(CA_F128_DATE).Text)
   strSupplierID = txtSupplierCode.id
   strAuthName = Trim$(cboAuthName.Text)
   strAuthPos = Trim$(txtAuthPos.Text)
   strConsignLoc = Trim$(txtConsignLoc.Text)
   strConsignPeriod = Format_Number(Trim$(txtConsignPeriod.Text), 0, False)
   strConsignPeriodType = EncodeConsignPeriodType(cboConsignPeriodType.listindex)

'   Select Case mPROCURE_METHOD
'      Case PROCURE_METHOD_DEAL, PROCURE_METHOD_SPECIFY
         strFinePercent = Format_Number(Trim$(txtFinePercentBuy.Text), 2, False)
         strFinePerDay = ""
'      Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
'         strFinePercent = Format_Number(Trim$(txtFinePercentHire.Text), 2, False)
'         strFinePerDay = Format_Number(Trim$(txtFinePerDay.Text), 2, False)
'   End Select

   strDesc1 = Trim$(txtDesc1.Text)
   strDesc2 = Trim$(txtDesc2.Text)
   strRemark1 = Trim$(txtRemark1.Text)
   strRemark2 = Trim$(txtRemark2.Text)
   strRemark3 = Trim$(txtRemark3.Text)
   strRemark4 = Trim$(txtRemark4.Text)
   strRemark5 = Trim$(txtRemark5.Text)
   strGFMISAccNo = Trim$(txtGFMISAccNo.Text)
   strGFMISAccName = Trim$(txtGFMISAccName.Text)
   strGFMISBankName = Trim$(txtGFMISBankName.Text)
   strVatAmount = Format_Number(CDbl(txtTotalAmount.Text) - CDbl(txtTotalAmountNoVat.Text), 2, False)
   strTotalAmountNoVat = Format_Number(txtTotalAmountNoVat.Text, 2, False)
   strTotalAmount = Format_Number(txtTotalAmount.Text, 2, False)
   
   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", strF101ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F122_ID", strF122ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCURE_METHOD", strPROCURE_METHOD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F128_NO", strF128No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F128_DATE", strF128Date) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SUPPLIER_ID", strSupplierID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUTH_NAME", strAuthName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUTH_POS", strAuthPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CONSIGN_LOC", strConsignLoc) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CONSIGN_PERIOD", strConsignPeriod) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CONSIGN_PERIOD_TYPE", strConsignPeriodType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FINE_PERCENT", strFinePercent) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FINE_PERDAY", strFinePerDay) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DESC1", strDesc1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DESC2", strDesc2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK1", strRemark1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK2", strRemark2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK3", strRemark3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK4", strRemark4) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK5", strRemark5) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_ACC_NO", strGFMISAccNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_ACC_NAME", strGFMISAccName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_BANK_NAME", strGFMISBankName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "VAT_AMOUNT", strVatAmount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMOUNT_NOVAT", strTotalAmountNoVat) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMOUNT", strTotalAmount) Then GoTo BEFORE_EXIT
   
   For i = 1 To mcArray.ItemCount
      strOfficeMatID = mcArray(i, GCOL.C_OFFICE_MAT_ID)
      strF128OrderNo = Format_Number(mcArray(i, GCOL.C_SEQUENCE), 0, False)
      strOfficeMatMakeID = mcArray(i, GCOL.C_OFFICE_MAT_MAKE_ID)
      strUnitID = mcArray(i, GCOL.C_UNIT_ID)
      strQuantity = Format_Number(mcArray(i, GCOL.C_QUANTITY), 0, False)
      strPrice = Format_Number(mcArray(i, GCOL.C_Price), 2, False)
      strMadeIn = mcArray(i, GCOL.C_MADE_IN)
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_ID", strOfficeMatID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "F128_ORDER_N", strF128OrderNo, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_MAKE_ID", strOfficeMatMakeID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "UNIT_ID", strUnitID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "PRICE", strPrice, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "MADE_IN", strMadeIn, i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   strRowCount = Trim$(CStr(mcArray.ItemCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", strRowCount) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_F128_NO Then
         mLock.UnlockUI
         If txtF128No.Enabled And txtF128No.Visible Then
            txtF128No.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   InsertF128 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertF128")
   Err.Raise gErrhandler.LastErrNo, "InsertF128", gErrhandler.LastErrMsg
End Function

Private Function UpdateF128() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strTmp As String
   
   Dim strF128ID As String
   Dim strF101ID As String
   Dim strF122ID As String
   Dim strPROCURE_METHOD As String
   Dim strOrgID As String
   Dim strF128No As String
   Dim strF128Date As String
   Dim strBudgetYear As String
   Dim strSupplierID As String
   Dim strAuthName As String
   Dim strAuthPos As String
   Dim strConsignLoc As String
   Dim strConsignPeriod As String
   Dim strConsignPeriodType As String
   Dim strFinePercent As String
   Dim strFinePerDay As String
   Dim strDesc1 As String
   Dim strDesc2 As String
   Dim strRemark1 As String
   Dim strRemark2 As String
   Dim strRemark3 As String
   Dim strRemark4 As String
   Dim strRemark5 As String
   Dim strGFMISAccNo As String
   Dim strGFMISAccName As String
   Dim strGFMISBankName As String
   Dim strVatAmount As String
   Dim strTotalAmountNoVat As String
   Dim strTotalAmount As String
   
   Dim strRowCount As String
   Dim strOfficeMatID As String
   Dim strF128OrderNo As String
   Dim strOfficeMatMakeID As String
   Dim strUnitID As String
   Dim strQuantity As String
   Dim strPrice As String
   Dim strMadeIn As String
   
   UpdateF128 = False
   
   strServiceName = "E10_UpdF128"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF128ID = mF128ID
   strF101ID = mF101ID
   strF122ID = mF122ID
   strPROCURE_METHOD = mPROCURE_METHOD
   strOrgID = gUser.ORG_ID
   strF128No = Trim$(txtF128No.Text)
   strF128Date = DateDMY2YMD(mskDate(CA_F128_DATE).Text)
   strBudgetYear = GetBudgetYear(mskDate(CA_F128_DATE).Text)
   strSupplierID = txtSupplierCode.id
   strAuthName = Trim$(cboAuthName.Text)
   strAuthPos = Trim$(txtAuthPos.Text)
   strConsignLoc = Trim$(txtConsignLoc.Text)
   strConsignPeriod = Format_Number(Trim$(txtConsignPeriod.Text), 0, False)
   strConsignPeriodType = EncodeConsignPeriodType(cboConsignPeriodType.listindex)

'   Select Case mPROCURE_METHOD
'      Case PROCURE_METHOD_DEAL, PROCURE_METHOD_SPECIFY
         strFinePercent = Format_Number(Trim$(txtFinePercentBuy.Text), 2, False)
         strFinePerDay = ""
'      Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING, PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
'         strFinePercent = Format_Number(Trim$(txtFinePercentHire.Text), 2, False)
'         strFinePerDay = Format_Number(Trim$(txtFinePerDay.Text), 2, False)
'   End Select

   strDesc1 = Trim$(txtDesc1.Text)
   strDesc2 = Trim$(txtDesc2.Text)
   strRemark1 = Trim$(txtRemark1.Text)
   strRemark2 = Trim$(txtRemark2.Text)
   strRemark3 = Trim$(txtRemark3.Text)
   strRemark4 = Trim$(txtRemark4.Text)
   strRemark5 = Trim$(txtRemark5.Text)
   
   strGFMISAccNo = Trim$(txtGFMISAccNo.Text)
   strGFMISAccName = Trim$(txtGFMISAccName.Text)
   strGFMISBankName = Trim$(txtGFMISBankName.Text)
   strVatAmount = Format_Number(CDbl(txtTotalAmount.Text) - CDbl(txtTotalAmountNoVat.Text), 2, False)
   strTotalAmountNoVat = Format_Number(txtTotalAmountNoVat.Text, 2, False)
   strTotalAmount = Format_Number(txtTotalAmount.Text, 2, False)
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", strF101ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F128_NO", strF128No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F128_DATE", strF128Date) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SUPPLIER_ID", strSupplierID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUTH_NAME", strAuthName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUTH_POS", strAuthPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CONSIGN_LOC", strConsignLoc) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CONSIGN_PERIOD", strConsignPeriod) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CONSIGN_PERIOD_TYPE", strConsignPeriodType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FINE_PERCENT", strFinePercent) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FINE_PERDAY", strFinePerDay) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DESC1", strDesc1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DESC2", strDesc2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK1", strRemark1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK2", strRemark2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK3", strRemark3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK4", strRemark4) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK5", strRemark5) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_ACC_NO", strGFMISAccNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_ACC_NAME", strGFMISAccName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_BANK_NAME", strGFMISBankName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "VAT_AMOUNT", strVatAmount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMOUNT_NOVAT", strTotalAmountNoVat) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMOUNT", strTotalAmount) Then GoTo BEFORE_EXIT
   
   For i = 1 To mcArray.ItemCount
      strOfficeMatID = mcArray(i, GCOL.C_OFFICE_MAT_ID)
      strF128OrderNo = Format_Number(mcArray(i, GCOL.C_SEQUENCE), 0, False)
      strOfficeMatMakeID = mcArray(i, GCOL.C_OFFICE_MAT_MAKE_ID)
      strUnitID = mcArray(i, GCOL.C_UNIT_ID)
      strQuantity = Format_Number(mcArray(i, GCOL.C_QUANTITY), 0, False)
      strPrice = Format_Number(mcArray(i, GCOL.C_Price), 2, False)
      strMadeIn = mcArray(i, GCOL.C_MADE_IN)
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_ID", strOfficeMatID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "F128_ORDER_N", strF128OrderNo, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_MAKE_ID", strOfficeMatMakeID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "UNIT_ID", strUnitID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "PRICE", strPrice, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "MADE_IN", strMadeIn, i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   strRowCount = Trim$(CStr(mcArray.ItemCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", strRowCount) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_F128_NO Then
         mLock.UnlockUI
         If txtF128No.Enabled And txtF128No.Visible Then
            txtF128No.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   UpdateF128 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF128")
   Err.Raise gErrhandler.LastErrNo, "UpdateF128", gErrhandler.LastErrMsg
End Function

Private Function DeleteF128() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strF128ID As String
   Dim strOrgID As String
   
   DeleteF128 = False
   
   strServiceName = "E10_DelF128"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF128ID = mF128ID
   strOrgID = gUser.ORG_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg) Then GoTo BEFORE_EXIT
   
   DeleteF128 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF128")
   Err.Raise gErrhandler.LastErrNo, "DeleteF128", gErrhandler.LastErrMsg
End Function
