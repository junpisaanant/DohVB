VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS229 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   " "
   ClientHeight    =   9120
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9120
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   7050
      TabIndex        =   74
      Top             =   6630
      Width           =   1905
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "ส่งส่วนกลาง"
      Height          =   375
      Left            =   5670
      TabIndex        =   72
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   68
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10365
      TabIndex        =   54
      Top             =   6630
      Width           =   1320
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   53
      Top             =   6630
      Width           =   1320
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6600
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการนำส่งเงินรายได้ดอกเบี้ย"
         Height          =   2860
         Index           =   1
         Left            =   90
         TabIndex        =   41
         Top             =   3165
         Width           =   11205
         Begin VB.CommandButton cmdBBAdddetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   9660
            TabIndex        =   43
            Top             =   270
            Width           =   1335
         End
         Begin VB.CommandButton cmdBBDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   9660
            TabIndex        =   42
            Top             =   720
            Width           =   1335
         End
         Begin GridEX20.GridEX grdBookBank 
            Height          =   1995
            Left            =   150
            TabIndex        =   44
            Top             =   210
            Width           =   9465
            _ExtentX        =   16695
            _ExtentY        =   3519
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
            FormatStyle(1)  =   "frmACCS229.frx":0000
            FormatStyle(2)  =   "frmACCS229.frx":015C
            FormatStyle(3)  =   "frmACCS229.frx":020C
            FormatStyle(4)  =   "frmACCS229.frx":02C0
            FormatStyle(5)  =   "frmACCS229.frx":0398
            FormatStyle(6)  =   "frmACCS229.frx":0450
            FormatStyle(7)  =   "frmACCS229.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS229.frx":0550
         End
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเอกสารอ้างอิงการนำส่งเงิน"
         Height          =   2860
         Index           =   0
         Left            =   90
         TabIndex        =   34
         Top             =   3165
         Width           =   11415
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   1680
            TabIndex        =   39
            Top             =   2310
            Width           =   1335
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   240
            TabIndex        =   35
            Top             =   2310
            Width           =   1335
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2000
            Left            =   240
            TabIndex        =   36
            Top             =   270
            Width           =   10935
            _ExtentX        =   19288
            _ExtentY        =   3519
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
            FormatStyle(1)  =   "frmACCS229.frx":0728
            FormatStyle(2)  =   "frmACCS229.frx":0884
            FormatStyle(3)  =   "frmACCS229.frx":0934
            FormatStyle(4)  =   "frmACCS229.frx":09E8
            FormatStyle(5)  =   "frmACCS229.frx":0AC0
            FormatStyle(6)  =   "frmACCS229.frx":0B78
            FormatStyle(7)  =   "frmACCS229.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmACCS229.frx":0C78
         End
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเงินประกันสัญญาที่ยึดได้"
         Height          =   2860
         Index           =   2
         Left            =   90
         TabIndex        =   58
         Top             =   3165
         Width           =   11415
         Begin VB.CommandButton cmdCreditorAdd 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   240
            TabIndex        =   60
            Top             =   2310
            Width           =   1335
         End
         Begin VB.CommandButton cmdCreditorDel 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   1680
            TabIndex        =   59
            Top             =   2310
            Width           =   1335
         End
         Begin GridEX20.GridEX grdCreditor 
            Height          =   2000
            Left            =   240
            TabIndex        =   61
            Top             =   270
            Width           =   10935
            _ExtentX        =   19288
            _ExtentY        =   3519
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
            FormatStyle(1)  =   "frmACCS229.frx":0E50
            FormatStyle(2)  =   "frmACCS229.frx":0FAC
            FormatStyle(3)  =   "frmACCS229.frx":105C
            FormatStyle(4)  =   "frmACCS229.frx":1110
            FormatStyle(5)  =   "frmACCS229.frx":11E8
            FormatStyle(6)  =   "frmACCS229.frx":12A0
            FormatStyle(7)  =   "frmACCS229.frx":1380
            ImageCount      =   0
            PrinterProperties=   "frmACCS229.frx":13A0
         End
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเงินประกันตัวลูกจ้างที่ยึดได้"
         Height          =   2860
         Index           =   3
         Left            =   3060
         TabIndex        =   62
         Top             =   3165
         Width           =   11415
         Begin VB.CommandButton cmdEmpDel 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   1680
            TabIndex        =   64
            Top             =   2340
            Width           =   1335
         End
         Begin VB.CommandButton cmdEmpAdd 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   240
            TabIndex        =   63
            Top             =   2340
            Width           =   1335
         End
         Begin GridEX20.GridEX grdEmp 
            Height          =   2000
            Left            =   240
            TabIndex        =   65
            Top             =   270
            Width           =   10935
            _ExtentX        =   19288
            _ExtentY        =   3519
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
            FormatStyle(1)  =   "frmACCS229.frx":1578
            FormatStyle(2)  =   "frmACCS229.frx":16D4
            FormatStyle(3)  =   "frmACCS229.frx":1784
            FormatStyle(4)  =   "frmACCS229.frx":1838
            FormatStyle(5)  =   "frmACCS229.frx":1910
            FormatStyle(6)  =   "frmACCS229.frx":19C8
            FormatStyle(7)  =   "frmACCS229.frx":1AA8
            ImageCount      =   0
            PrinterProperties=   "frmACCS229.frx":1AC8
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   420
         Left            =   120
         TabIndex        =   25
         Top             =   6000
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   26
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
            TabIndex        =   27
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
            TabIndex        =   28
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
            TabIndex        =   29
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
            Left            =   120
            TabIndex        =   33
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2790
            TabIndex        =   32
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   31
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
            TabIndex        =   30
            Top             =   120
            Width           =   675
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FFFFFF&
         Height          =   2985
         Left            =   120
         TabIndex        =   5
         Top             =   105
         Width           =   11415
         Begin VB.CommandButton cmdReason 
            Caption         =   "หมายเหตุจากส่วนกลาง"
            Height          =   375
            Left            =   5480
            TabIndex        =   73
            Top             =   2190
            Width           =   1815
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   6480
            Style           =   1  'Graphical
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   810
            Width           =   375
         End
         Begin EMS.SmartTextBox txtGfRefNo 
            Height          =   315
            Left            =   8850
            TabIndex        =   67
            Top             =   810
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.CommandButton cmdDocType 
            Caption         =   "..."
            Height          =   320
            Left            =   6480
            TabIndex        =   45
            Top             =   1170
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   3165
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   810
            Width           =   375
         End
         Begin VB.CommandButton cmdSendTresuryNo 
            Caption         =   "..."
            Height          =   300
            Left            =   4125
            TabIndex        =   6
            Top             =   450
            Width           =   375
         End
         Begin EMS.SmartTextBox txtSendTresuryAmt 
            Height          =   315
            Left            =   8850
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   2610
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   16711680
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtGF13No 
            Height          =   315
            Left            =   8850
            TabIndex        =   8
            Top             =   1530
            Width           =   1965
            _ExtentX        =   3466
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
         Begin EMS.SmartTextBox txtDepositId 
            Height          =   315
            Left            =   5670
            TabIndex        =   9
            Top             =   1530
            Width           =   1185
            _ExtentX        =   2090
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
         Begin EMS.SmartTextBox txtPayInNo 
            Height          =   315
            Left            =   2025
            TabIndex        =   10
            Top             =   1530
            Width           =   2595
            _ExtentX        =   4577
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
         Begin EMS.SmartTextBox txtGF16No 
            Height          =   315
            Left            =   8850
            TabIndex        =   11
            Top             =   1890
            Width           =   1965
            _ExtentX        =   3466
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
         Begin EMS.SmartTextBox txtGF10No 
            Height          =   315
            Left            =   8850
            TabIndex        =   12
            Top             =   1170
            Width           =   1965
            _ExtentX        =   3466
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
         Begin EMS.SmartTextBox txtSendTresuryNo 
            Height          =   315
            Left            =   2025
            TabIndex        =   14
            Top             =   450
            Width           =   2070
            _ExtentX        =   3651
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
            Index           =   0
            Left            =   2025
            TabIndex        =   15
            Top             =   810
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
         Begin EMS.SmartTextBox txtGF15No 
            Height          =   315
            Left            =   8850
            TabIndex        =   37
            Top             =   2250
            Width           =   1965
            _ExtentX        =   3466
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
         Begin EMS.SmartTextBox txtDocTypeName 
            Height          =   315
            Left            =   2025
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   1170
            Width           =   4395
            _ExtentX        =   7752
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
         Begin EMS.ComboSelect cboSenderName 
            Height          =   315
            Left            =   2025
            TabIndex        =   47
            Top             =   1890
            Width           =   3390
            _ExtentX        =   5980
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
            RoleName        =   "ผู้บันทึก"
         End
         Begin EMS.SmartTextBox txtSenderPos 
            Height          =   315
            Left            =   2025
            TabIndex        =   48
            Top             =   2250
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
         Begin EMS.SmartTextBox txtFundCode 
            Height          =   315
            Left            =   8850
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   450
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   16711680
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   5710
            TabIndex        =   56
            Top             =   450
            Width           =   705
            _ExtentX        =   1244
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   5320
            TabIndex        =   70
            Top             =   810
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
         Begin VB.Label lblRoDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ผ่านรายการ RO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3810
            TabIndex        =   71
            Top             =   863
            Width           =   1440
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่อ้างอิง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7890
            TabIndex        =   66
            Top             =   870
            Width           =   855
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เอกสารการนำส่ง"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   240
            Left            =   8580
            TabIndex        =   57
            Top             =   150
            Width           =   2655
         End
         Begin VB.Label lblLocation 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4740
            TabIndex        =   55
            Top             =   510
            Width           =   870
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสศูนย์ต้นทุน"
            Height          =   195
            Left            =   7665
            TabIndex        =   52
            Top             =   510
            Width           =   1080
         End
         Begin VB.Label lblDocRef 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   765
            TabIndex        =   50
            Top             =   2310
            Width           =   1140
         End
         Begin VB.Label lblReceiptUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1170
            TabIndex        =   49
            Top             =   1950
            Width           =   735
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Left            =   10920
            TabIndex        =   40
            Top             =   2670
            Width           =   375
         End
         Begin VB.Label lblGF15 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ GF15"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7965
            TabIndex        =   38
            Top             =   2310
            Width           =   780
         End
         Begin VB.Label lblGF10 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ GF10"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7965
            TabIndex        =   24
            Top             =   1230
            Width           =   780
         End
         Begin VB.Label lblReiptType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทรายรับที่นำส่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   420
            TabIndex        =   23
            Top             =   1230
            Width           =   1485
         End
         Begin VB.Label lblDoc_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เอกสารการนำส่ง"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   390
            TabIndex        =   22
            Top             =   510
            Width           =   1515
         End
         Begin VB.Label lblPayInDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ใบนำฝาก (Pay in)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   345
            TabIndex        =   21
            Top             =   863
            Width           =   1560
         End
         Begin VB.Label lblGF16 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ GF16"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7965
            TabIndex        =   20
            Top             =   1950
            Width           =   780
         End
         Begin VB.Label lblMoney 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเงินฝาก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4770
            TabIndex        =   19
            Top             =   1590
            Width           =   840
         End
         Begin VB.Label lblGF13 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ GF13"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7965
            TabIndex        =   18
            Top             =   1590
            Width           =   780
         End
         Begin VB.Label lblSendMoney 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่นำส่ง"
            Height          =   195
            Left            =   7515
            TabIndex        =   17
            Top             =   2670
            Width           =   1230
         End
         Begin VB.Label lblPayIn_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบนำฝาก (Pay in)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   300
            TabIndex        =   16
            Top             =   1590
            Width           =   1605
         End
      End
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ยกเลิกนำส่งเงิน"
      Height          =   375
      Left            =   2760
      TabIndex        =   3
      Top             =   6630
      Width           =   1485
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   2
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10340
      TabIndex        =   1
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4290
      TabIndex        =   0
      Top             =   6630
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS229"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmACCS229"
Private Const SCREEN_ID As String = "ACCS229"
Private Const TITLE_NAME As String = "การนำส่งเงิน"

Private Enum COL_CREDITOR
   CHK = 0
   CRT_BUDGET_YEAR
   CRT_BAIL_RE_DATE
   RCP_NO
   RCP_DESC
   CRT_AMT
   STATUS_DESC
   RCP_ID
   CHEQUE_ID
   CRT_BAIL_RE_ID
   TRANS_FLAG
   count
End Enum

Private Enum COL_EMP
   CHK = 0
   EMP_BUDGET_YEAR
   EMP_BAIL_RE_DATE
   RCP_NO
   Description
   EMP_AMT
   STATUS_DESC
   Card_ID
   EMP_BAIL_RE_ID
   RCP_ID
   detail
   CHEQUE_ID
   TRANS_FLAG
   count
End Enum

Private Enum COL
   CHK
   RENT_YYYYMM
   DOC_BUDGET_YEAR
   RCP_BUDGET_YEAR
   RCP_DATE
   RCP_NO
   RCP_DESC
   RCP_REF_DOC
   CHEQUE_NO
   TRANS_DATE
   RCP_AMT
   RCP_ID
   CHEQUE_ID
   TRANS_FLAG
   BANK_TRANSF_FLAG
   DUES_AMT
   BOOK_BANK_TYPE
   count
End Enum

Private Enum COL_BOOKBANK
   SEND_BOOK_BANK_NAME
   SEND_BOOK_BANK_NO
   DPS_INT_SEQ_NO
   DPS_RCP_NO
   DPS_INT_AMT
   DPS_INT_ID
   SEND_BOOK_BANK_ID
   BANK_TRANS_ID
   DPS_RCP_ID
   count
End Enum

Private mClsJournal As clsAccJournal
Private mLock As ClsLockUI
Private mCGridEx As CGridEX, mCGridEXBookBank As CGridEX
Private mCArray As CgrdArray, mCArrayBookBank As CgrdArray
Private mCArrayCreditor As CgrdArray
Private mcGridEXCreditor As CGridEX
Private mCArrayEmp As CgrdArray
Private mcGridEXEmp As CGridEX
Private mDataBookBank As CgrdArray
Private iMode As Enum_ScrMode
Private ImodeDetail As Enum_ScrMode
Private mStatus As String
Private mReceiveFlag As String
Private bFromM201 As Boolean
Private bFrom251 As Boolean
Private bSendTreasuryNo As String
Private mSendFlag As String
Private mReturnDate As String
Private mReturnReason As String

Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property

Public Property Let pFrom251(val As Boolean)
   bFrom251 = val
End Property

Public Property Let pSendTreasuryNo(val As String)
   bSendTreasuryNo = val
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long, m_ColCount_Account As Long
Dim m_GXColumns() As GXColumn, m_GXColumns_Account() As GXColumn
Dim m_ColCountCreditor As Long
Dim m_GXColumnsCreditor() As GXColumn
Dim m_ColCountEmp As Long
Dim m_GXColumnsEMp() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCGridEXBookBank = New CGridEX
Set mcGridEXCreditor = New CGridEX
Set mcGridEXEmp = New CGridEX
Set mCArray = New CgrdArray
Set mCArrayBookBank = New CgrdArray
Set mCArrayCreditor = New CgrdArray
Set mCArrayEmp = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call Grid_Init_Default(grdBookBank, True, True, True)
   Call Grid_Init_Default(grdCreditor, True, True, True)
   Call Grid_Init_Default(grdEmp, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter, , , False)
   If txtDocTypeName.tag = "1" Or txtDocTypeName.tag = "2" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน/ปี", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าปีงบประมาณ", 3, jgexAlignCenter)
   ElseIf txtDocTypeName.tag = "3" Or txtDocTypeName.tag = "4" Or txtDocTypeName.tag = "19" Or txtDocTypeName.tag = "20" Or txtDocTypeName.tag = "24" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน/ปี", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่ประกาศขาย", 4, jgexAlignCenter)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน/ปี", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าปีงบประมาณ", 0, jgexAlignCenter, , , False)
   End If
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ตามใบเสร็จฯ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดใบเสร็จ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิงการชำระ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็คนำฝาก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่นำฝาก/โอนเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns_Account, m_ColCount_Account, jgexText, jgexEditNone, "ชื่อบัญชี", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns_Account, m_ColCount_Account, jgexText, jgexEditNone, "เลขที่บัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Account, m_ColCount_Account, jgexText, jgexEditNone, "ดอกเบี้ยงวดที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Account, m_ColCount_Account, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns_Account, m_ColCount_Account, jgexText, jgexEditNone, "จำนวนเงินดอกเบี้ย", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns_Account, m_ColCount_Account, jgexText, jgexEditNone, "dps_ins_id", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns_Account, m_ColCount_Account, jgexText, jgexEditNone, "send_book_bank_id", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns_Account, m_ColCount_Account, jgexText, jgexEditNone, "bank_trans_id", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns_Account, m_ColCount_Account, jgexText, jgexEditNone, "rcp_id", 0, jgexAlignRight, , , False)

   Call AddGridColumn(m_GXColumnsCreditor, m_ColCountCreditor, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumnsCreditor, m_ColCountCreditor, jgexText, jgexEditNone, "ปีงบประมาณที่ยึด", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumnsCreditor, m_ColCountCreditor, jgexText, jgexEditNone, "วันที่ยึดเงินประกัน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumnsCreditor, m_ColCountCreditor, jgexText, jgexEditNone, "อ้างอิงใบเสร็จรับเงินเลขที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumnsCreditor, m_ColCountCreditor, jgexText, jgexEditNone, "รายละเอียด", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumnsCreditor, m_ColCountCreditor, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumnsCreditor, m_ColCountCreditor, jgexText, jgexEditNone, "สถานะการนำฝาก", 3, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumnsEMp, m_ColCountEmp, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumnsEMp, m_ColCountEmp, jgexText, jgexEditNone, "ปีงบประมาณที่ยึด", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumnsEMp, m_ColCountEmp, jgexText, jgexEditNone, "วันที่ยึดเงินประกัน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumnsEMp, m_ColCountEmp, jgexText, jgexEditNone, "อ้างอิงใบเสร็จรับเงินเลขที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumnsEMp, m_ColCountEmp, jgexText, jgexEditNone, "รายละเอียด", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumnsEMp, m_ColCountEmp, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumnsEMp, m_ColCountEmp, jgexText, jgexEditNone, "สถานะการนำฝาก", 3, jgexAlignLeft)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, 19, 300)
   Call CrateGrid(grdBookBank, m_GXColumns_Account, 15, 300)
   Call CrateGrid(grdCreditor, m_GXColumnsCreditor, 19, 300)
   Call CrateGrid(grdEmp, m_GXColumnsEMp, 19, 300)

   Call mCArray.Init(COL.count)
   Call mCArrayBookBank.Init(COL_BOOKBANK.count)
   Call mCArrayCreditor.Init(COL_CREDITOR.count)
   Call mCArrayEmp.Init(COL_EMP.count)

   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEXBookBank.InitObject(grdBookBank, mCArrayBookBank, , False)
   Call mcGridEXCreditor.InitObject(grdCreditor, mCArrayCreditor, , False)
   Call mcGridEXEmp.InitObject(grdEmp, mCArrayEmp, , False)
   
'   grdData.Columns(2).Width = 400
'   grdData.Columns(3).Width = 1650
'   grdData.Columns(4).Width = 1680
'   grdData.Columns(5).Width = 4020
'   grdData.Columns(6).Width = 2040
'   grdData.Columns(7).Width = 2000
'   grdData.Columns(8).Width = 1695
'   grdData.Columns(9).Width = 1980
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

   mCGridEXBookBank.AutoSortColumn = False
   mCGridEXBookBank.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDoc_NO_Click()
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoc_NO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle
   Dim i As Integer
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   Set mDataBookBank = New CgrdArray
   
   
   cboSenderName.Clone = gCboOfficer
   cboSenderName.LockLevel = cbsOffice
   
   Frame(0).Top = 3165
   Frame(0).Left = 120
   Frame(0).Width = 11415
   Frame(0).Height = 2860
   
   
   Frame(1).Top = Frame(0).Top
   Frame(1).Left = Frame(0).Left
   Frame(1).Width = Frame(0).Width
   Frame(1).Height = Frame(0).Height
   
   Frame(2).Top = Frame(0).Top
   Frame(2).Left = Frame(0).Left
   Frame(2).Width = Frame(0).Width
   Frame(2).Height = Frame(0).Height
   
   Frame(3).Top = Frame(0).Top
   Frame(3).Left = Frame(0).Left
   Frame(3).Width = Frame(0).Width
   Frame(3).Height = Frame(0).Height
   
   i = 0
   Call SetSmartTextBoxProperty(txtSendTresuryNo, i, , , 20)
   Call SetCtrlProperty(cmdSendTresuryNo, i)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, 4)
   
   Call SetMskEdBoxProperty(mskDate(0), i, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(0), i)
   
   Call SetMskEdBoxProperty(mskDate(1), i, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(1), i)
   
   Call SetSmartTextBoxProperty(txtDocTypeName, i, True)
   Call SetCtrlProperty(cmdDocType, i)
   
   Call SetSmartTextBoxProperty(txtPayInNo, i, , eNumberOnly, 16)
   Call SetSmartTextBoxProperty(txtDepositId, i, , eNumberOnly, 5)

   Call SetCtrlProperty(cboSenderName, i)
   Call SetSmartTextBoxProperty(txtSenderPos, i, , , 100)
   Call SetSmartTextBoxProperty(txtFundCode, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtGfRefNo, i, , , 10, Align_Center)
   Call SetSmartTextBoxProperty(txtGF10No, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtGF13No, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtGF16NO, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtGF15NO, i, , eNumberOnly, 10)
   
   txtSendTresuryAmt.TabIndex = i: i = i + 1
   
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdAddDetail, i)
   Call SetCtrlProperty(cmdDeleteDetail, i)
   
   Call SetCtrlProperty(grdCreditor, i)
   Call SetCtrlProperty(cmdCreditorAdd, i)
   Call SetCtrlProperty(cmdCreditorDel, i)
   
   Call SetCtrlProperty(grdEmp, i)
   Call SetCtrlProperty(cmdEmpAdd, i)
   Call SetCtrlProperty(cmdEmpDel, i)
   
'   Call SetCtrlProperty(cboBookBank, i)
'   Call SetSmartTextBoxProperty(txtBookBankNo, i, True, , , Align_Center)
'   Call SetCtrlProperty(optSeq1, i)
'   Call SetCtrlProperty(optSeq2, i)
'   Call SetSmartTextBoxProperty(txtDpsIntAmt, i, , eCurrency)
   Call SetCtrlProperty(cmdBBAdddetail, i)
   Call SetCtrlProperty(cmdBBDeleteDetail, i)
'   Call SetCtrlProperty(cmdBBSave, i)
'   Call SetCtrlProperty(cmdBBCancel, i)
   Call SetCtrlProperty(grdBookBank, i)
   
   Call SetCtrlProperty(cmdReason, i)
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdSend, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   
   Call initGrid
   Call OnCmdDocTypeChange
   
   Call SetIMode(Initial)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetDefaultControl()
On Error GoTo ErrHandle
   
   txtBudgetYear.Text = gUser.Default_Budget_Year
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGrid()
On Error GoTo ErrHandle
   Dim Row As Long
      
   If txtDocTypeName.tag = "14" Then
      
      Row = grdBookBank.Row
      
      If Row < 1 Or mCArrayBookBank.ItemCount < 0 Or (ImodeDetail = Add Or ImodeDetail = edit) Then
'         Call ClearControlDetail
         GoTo BEFORE_EXIT
      End If
     
   Else

   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboSenderName_Change()
On Error GoTo ErrHandle
   txtSenderPos.Text = cboSenderName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSenderName_Click()
On Error GoTo ErrHandle
   txtSenderPos.Text = cboSenderName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Click")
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
   
   Call SetIMode(Add)
   
   mLock.UnlockUI
'   If cmdDocType.Enabled Then cmdDocType.SetFocus
   If mskDate(0).Enabled Then mskDate(0).SetFocus
   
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

Private Function A2_GetSendTreasury() As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long
   Dim cls As clsPipeData
   Dim RowCount As Long
   Dim i As Long
   Dim pSASD As Long
   Dim pdata() As String
   Dim mChkFlag As String
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_NO", Trim$(txtSendTresuryNo.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetSendTreasury", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   txtSendTresuryNo.Text = gSaSc.SASDGetValue(rcode, "SEND_TREASURY_NO")
   txtSendTresuryNo.tag = gSaSc.SASDGetValue(rcode, "SEND_TREASURY_ID")
   txtBudgetYear.Text = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR")
   txtFundCode.Text = gSaSc.SASDGetValue(rcode, "FUND_CODE")
   
   txtDocTypeName.Text = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_NAME")
   txtDocTypeName.tag = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   mskDate(0).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "PAY_IN_DATE"))
   txtPayInNo.Text = gSaSc.SASDGetValue(rcode, "PAY_IN_NO")
   txtDepositId.Text = gSaSc.SASDGetValue(rcode, "DEPOSIT_ID")
   txtGfRefNo.Text = gSaSc.SASDGetValue(rcode, "GF_REF_NO")
   txtGF10No.Text = gSaSc.SASDGetValue(rcode, "GF10_NO")
   txtGF16NO.Text = gSaSc.SASDGetValue(rcode, "GF16_NO")
   txtGF13No.Text = gSaSc.SASDGetValue(rcode, "GF13_NO")
   txtGF15NO.Text = gSaSc.SASDGetValue(rcode, "GF15_NO")
   txtSendTresuryAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "SEND_TREASURY_AMT"))
   cboSenderName.Text = gSaSc.SASDGetValue(rcode, "SENDER_NAME")
   txtSenderPos.Text = gSaSc.SASDGetValue(rcode, "SENDER_POS")
   mReceiveFlag = gSaSc.SASDGetValue(rcode, "RECEIVE_FLAG")
   mStatus = gSaSc.SASDGetValue(rcode, "STATUS")
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   mskDate(1).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "RO_DATE"))
   mSendFlag = gSaSc.SASDGetValue(rcode, "SEND_FLAG")
   mReturnReason = gSaSc.SASDGetValue(rcode, "RETURN_REASON")
   mReturnDate = ThaiDate(gSaSc.SASDGetValue(rcode, "RETURN_DATE"))
   mChkFlag = gSaSc.SASDGetValue(rcode, "CHK_FLAG")
   
   Call initGrid
   
   mCArrayBookBank.Clear
   mCArray.Clear
   mCArrayCreditor.Clear
   mCArrayEmp.Clear
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   
   If txtDocTypeName.tag = "14" Then
      Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_BOOKBANK.count, rcode)
      Call cls.SetValue(COL_BOOKBANK.SEND_BOOK_BANK_NAME, "SEND_BOOK_BANK_NAME")
      Call cls.SetValue(COL_BOOKBANK.SEND_BOOK_BANK_NO, "SEND_BOOK_BANNK_NO")
      Call cls.SetValue(COL_BOOKBANK.DPS_INT_SEQ_NO, "DPS_INT_SEQ_NO")
      Call cls.SetValue(COL_BOOKBANK.DPS_INT_AMT, "DPS_INT_AMT")
      Call cls.SetValue(COL_BOOKBANK.DPS_INT_ID, "DPS_INT_ID")
      Call cls.SetValue(COL_BOOKBANK.SEND_BOOK_BANK_ID, "SEND_BOOK_BANK_ID")
      Call cls.SetValue(COL_BOOKBANK.DPS_RCP_ID, "DPS_RCP_ID")
      Call cls.SetValue(COL_BOOKBANK.DPS_RCP_NO, "DPS_RCP_NO")
      
      For i = 1 To RowCount
         ReDim pdata(0 To COL_BOOKBANK.count) As String
         pdata(COL_BOOKBANK.SEND_BOOK_BANK_NAME) = cls.GetValue(COL_BOOKBANK.SEND_BOOK_BANK_NAME)
         pdata(COL_BOOKBANK.SEND_BOOK_BANK_NO) = Format_BookBankNo(cls.GetValue(COL_BOOKBANK.SEND_BOOK_BANK_NO))
         pdata(COL_BOOKBANK.DPS_INT_SEQ_NO) = cls.GetValue(COL_BOOKBANK.DPS_INT_SEQ_NO)
         pdata(COL_BOOKBANK.DPS_INT_AMT) = Format_Money(cls.GetValue(COL_BOOKBANK.DPS_INT_AMT))
         pdata(COL_BOOKBANK.DPS_INT_ID) = cls.GetValue(COL_BOOKBANK.DPS_INT_ID)
         pdata(COL_BOOKBANK.SEND_BOOK_BANK_ID) = cls.GetValue(COL_BOOKBANK.SEND_BOOK_BANK_ID)
         pdata(COL_BOOKBANK.DPS_RCP_ID) = cls.GetValue(COL_BOOKBANK.DPS_RCP_ID)
         pdata(COL_BOOKBANK.DPS_RCP_NO) = cls.GetValue(COL_BOOKBANK.DPS_RCP_NO)
         mCArrayBookBank.Add pdata
      Next i
            
   Else
      If txtDocTypeName.tag <> "15" And txtDocTypeName.tag <> "16" Then
         Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
         
         Call cls.SetValue(COL.RENT_YYYYMM, "RENT_YYYYMM")
         Call cls.SetValue(COL.DOC_BUDGET_YEAR, "DOC_BUDGET_YEAR")
         Call cls.SetValue(COL.RCP_DATE, "RCP_DATE")
         Call cls.SetValue(COL.RCP_NO, "RCP_NO")
         Call cls.SetValue(COL.RCP_BUDGET_YEAR, "RCP_BUDGET_YEAR")
         Call cls.SetValue(COL.RCP_DESC, "RCP_DESC")
         Call cls.SetValue(COL.RCP_REF_DOC, "REF_DOC_NO")
         Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
         Call cls.SetValue(COL.TRANS_DATE, "TRANS_DATE")
         Call cls.SetValue(COL.RCP_AMT, "RCP_AMT")
         Call cls.SetValue(COL.RCP_ID, "RCP_ID")
         Call cls.SetValue(COL.CHEQUE_ID, "CHEQUE_ID")
         Call cls.SetValue(COL.TRANS_FLAG, "TRANS_FLAG")
         Call cls.SetValue(COL.BANK_TRANSF_FLAG, "BANK_TRANSF_FLAG")
         Call cls.SetValue(COL.DUES_AMT, "DUES_AMT")
         Call cls.SetValue(COL.BOOK_BANK_TYPE, "BOOK_BANK_TYPE")

         For i = 1 To RowCount
            ReDim pdata(0 To COL.count) As String
            pdata(COL.RENT_YYYYMM) = cls.GetValue(COL.RENT_YYYYMM)
            pdata(COL.DOC_BUDGET_YEAR) = cls.GetValue(COL.DOC_BUDGET_YEAR)
            pdata(COL.RCP_DATE) = ThaiDate(cls.GetValue(COL.RCP_DATE))
            pdata(COL.RCP_NO) = cls.GetValue(COL.RCP_NO)
            pdata(COL.RCP_BUDGET_YEAR) = cls.GetValue(COL.RCP_BUDGET_YEAR)
            pdata(COL.RCP_DESC) = cls.GetValue(COL.RCP_DESC)
            pdata(COL.RCP_REF_DOC) = cls.GetValue(COL.RCP_REF_DOC)
            pdata(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
            pdata(COL.TRANS_DATE) = ThaiDate(cls.GetValue(COL.TRANS_DATE))
            pdata(COL.RCP_AMT) = Format_Money(cls.GetValue(COL.RCP_AMT))
            pdata(COL.RCP_ID) = cls.GetValue(COL.RCP_ID)
            pdata(COL.CHEQUE_ID) = cls.GetValue(COL.CHEQUE_ID)
            pdata(COL.TRANS_FLAG) = cls.GetValue(COL.TRANS_FLAG)
            pdata(COL.BANK_TRANSF_FLAG) = cls.GetValue(COL.BANK_TRANSF_FLAG)
            pdata(COL.DUES_AMT) = cls.GetValue(COL.DUES_AMT)
            pdata(COL.BOOK_BANK_TYPE) = cls.GetValue(COL.BOOK_BANK_TYPE)
            
            mCArray.Add pdata
         Next i
      ElseIf txtDocTypeName.tag = "15" Then

         Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
         Call cls.SetValue(COL_CREDITOR.CRT_BUDGET_YEAR, "CRT_BUDGET_YEAR")
         Call cls.SetValue(COL_CREDITOR.CRT_BAIL_RE_DATE, "CRT_BAIL_RE_DATE")
         Call cls.SetValue(COL_CREDITOR.RCP_NO, "RCP_NO")
         Call cls.SetValue(COL_CREDITOR.RCP_DESC, "RCP_DESC")
         Call cls.SetValue(COL_CREDITOR.CRT_AMT, "CRT_AMT")
         Call cls.SetValue(COL_CREDITOR.RCP_ID, "RCP_ID")
         Call cls.SetValue(COL_CREDITOR.CHEQUE_ID, "CHEQUE_ID")
         Call cls.SetValue(COL_CREDITOR.CRT_BAIL_RE_ID, "CRT_BAIL_RE_ID")
         Call cls.SetValue(COL_CREDITOR.TRANS_FLAG, "TRANS_FLAG")
                  
         For i = 0 To RowCount - 1
            ReDim pdata(0 To COL_CREDITOR.count) As String
            pdata(COL_CREDITOR.CHK) = 0
            pdata(COL_CREDITOR.CRT_BUDGET_YEAR) = cls.GetValue(COL_CREDITOR.CRT_BUDGET_YEAR)
            pdata(COL_CREDITOR.CRT_BAIL_RE_DATE) = ThaiDate(cls.GetValue(COL_CREDITOR.CRT_BAIL_RE_DATE))
            pdata(COL_CREDITOR.RCP_NO) = cls.GetValue(COL_CREDITOR.RCP_NO)
            pdata(COL_CREDITOR.RCP_DESC) = cls.GetValue(COL_CREDITOR.RCP_DESC)
            pdata(COL_CREDITOR.CRT_AMT) = Format_Money(cls.GetValue(COL_CREDITOR.CRT_AMT))
            pdata(COL_CREDITOR.RCP_ID) = cls.GetValue(COL_CREDITOR.RCP_ID)
            pdata(COL_CREDITOR.CHEQUE_ID) = cls.GetValue(COL_CREDITOR.CHEQUE_ID)
            pdata(COL_CREDITOR.CRT_BAIL_RE_ID) = cls.GetValue(COL_CREDITOR.CRT_BAIL_RE_ID)
            pdata(COL_CREDITOR.TRANS_FLAG) = cls.GetValue(COL_CREDITOR.TRANS_FLAG)
            If pdata(COL_CREDITOR.TRANS_FLAG) = "Y" Then
               pdata(COL_CREDITOR.STATUS_DESC) = "นำฝากแล้ว"
            Else
               pdata(COL_CREDITOR.STATUS_DESC) = "ยังไม่นำฝาก"
            End If
            mCArrayCreditor.Add pdata
            
         Next i
         
      ElseIf txtDocTypeName.tag = "16" Then
      
         Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_EMP.count, rcode)
         Call cls.SetValue(COL_EMP.EMP_BUDGET_YEAR, "EMP_BUDGET_YEAR")
         Call cls.SetValue(COL_EMP.EMP_BAIL_RE_DATE, "EMP_BAIL_RE_DATE")
         Call cls.SetValue(COL_EMP.RCP_NO, "RCP_NO")
         Call cls.SetValue(COL_EMP.detail, "DETAIL")
         Call cls.SetValue(COL_EMP.EMP_AMT, "EMP_AMT")
         Call cls.SetValue(COL_EMP.Card_ID, "CARD_ID")
         Call cls.SetValue(COL_EMP.EMP_BAIL_RE_ID, "EMP_BAIL_RE_ID")
         Call cls.SetValue(COL_EMP.RCP_ID, "RCP_ID")
         Call cls.SetValue(COL_EMP.CHEQUE_ID, "CHEQUE_ID")
         Call cls.SetValue(COL_EMP.TRANS_FLAG, "TRANS_FLAG")
         
         For i = 0 To RowCount - 1
            ReDim pdata(0 To COL_EMP.count) As String
            pdata(COL_EMP.CHK) = 0
            pdata(COL_EMP.EMP_BUDGET_YEAR) = cls.GetValue(COL_EMP.EMP_BUDGET_YEAR)
            pdata(COL_EMP.EMP_BAIL_RE_DATE) = ThaiDate(cls.GetValue(COL_EMP.EMP_BAIL_RE_DATE))
            pdata(COL_EMP.RCP_NO) = cls.GetValue(COL_EMP.RCP_NO)
            pdata(COL_EMP.detail) = cls.GetValue(COL_EMP.detail)
            pdata(COL_EMP.EMP_AMT) = Format_Money(cls.GetValue(COL_EMP.EMP_AMT))
            pdata(COL_EMP.Card_ID) = cls.GetValue(COL_EMP.Card_ID)
            pdata(COL_EMP.EMP_BAIL_RE_ID) = cls.GetValue(COL_EMP.EMP_BAIL_RE_ID)
            pdata(COL_EMP.RCP_ID) = cls.GetValue(COL_EMP.RCP_ID)
            pdata(COL_EMP.CHEQUE_ID) = cls.GetValue(COL_EMP.CHEQUE_ID)
            pdata(COL_EMP.Description) = pdata(COL_EMP.detail) & " (" & Format_CardID(pdata(COL_EMP.Card_ID)) & ")"
            pdata(COL_EMP.TRANS_FLAG) = cls.GetValue(COL_EMP.TRANS_FLAG)
            If pdata(COL_EMP.TRANS_FLAG) = "Y" Then
               pdata(COL_EMP.STATUS_DESC) = "นำฝากแล้ว"
            Else
               pdata(COL_EMP.STATUS_DESC) = "ยังไม่นำฝาก"
            End If

            mCArrayEmp.Add pdata
            
         Next i
      End If
   End If
   
   Call OnCmdDocTypeChange
   
   A2_GetSendTreasury = True
   
BEFORE_EXIT:
   mCGridEx.Rebind
   mcGridEXCreditor.Rebind
   mcGridEXEmp.Rebind
   mCGridEXBookBank.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   mCGridEx.Rebind
   mCGridEXBookBank.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetSendTreasury")
   err.Raise gErrhandler.LastErrNo, "A2_GetSendTreasury", gErrhandler.LastErrMsg
End Function

Private Sub GetData()
On Error GoTo ErrHandle
   
   If Not A2_GetSendTreasury Then
      Call SetIMode(Initial)
   Else
      Call SetIMode(Ready)
      Call FocusGrid
   End If
   
   If mStatus = "N" Then
      lblStatus.Caption = "สถานะ : ยกเลิก"
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      cmdSend.Visible = False
      cmdReason.Visible = False
      
  ElseIf mStatus = "Y" And mReceiveFlag = "N" And (mSendFlag = "W" Or mSendFlag = "R") Then
      lblStatus.Caption = "สถานะ : รอส่งส่วนกลาง"
      cmdEdit.Visible = True
      cmdEdit.Enabled = True
      cmdDelete.Visible = True
      cmdDelete.Enabled = True
      If gUser.ORG_CENTER = "N" Then
            cmdSend.Visible = True
            cmdSend.Enabled = True
            If mReturnReason <> "" Then
                cmdReason.Visible = True
                cmdReason.Enabled = True
            Else
                cmdReason.Visible = False
            End If
      Else
            cmdSend.Visible = False
            cmdSend.Enabled = False
            cmdReason.Visible = False
      End If
      
   ElseIf mStatus = "Y" And mReceiveFlag = "N" And mSendFlag = "S" Then
      lblStatus.Caption = "สถานะ : รอส่วนกลางตรวจรับ"
      If gUser.ORG_CENTER = "N" Then
        cmdEdit.Visible = False
        cmdDelete.Visible = False
      Else
        cmdEdit.Visible = True
        cmdDelete.Visible = True
      End If
      
      cmdSend.Visible = False
      cmdSend.Enabled = False
      cmdReason.Visible = False
      
   ElseIf mStatus = "Y" And mReceiveFlag = "Y" Then
      lblStatus.Caption = "สถานะ : ส่วนกลางตรวจรับเงินแล้ว"
      cmdEdit.Visible = False
      cmdSend.Visible = False
      cmdDelete.Visible = False
      cmdReason.Visible = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpArray As CgrdArray
   Dim frm As frmACCS230
   Dim pdata() As String
   Dim i As Long
   Dim j As Long
   
   If Not AccValidate_Lengh(txtDocTypeName.Text, "ประเภทรายรับที่นำส่ง", 1, 250, True) Then
      mLock.UnlockUI
      cmdDocType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmACCS230
   Set tmpArray = New CgrdArray
   
   Call CloneCGridArray(mCArray, tmpArray)
   Set frm.pSelectArray = tmpArray
   
   frm.pBudgetYear = txtBudgetYear.Text
   frm.pDocTypeName = txtDocTypeName.Text
   frm.pRevenueTypeId = txtDocTypeName.tag
   frm.Show vbModal
   
   Load frm
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   Set tmpArray = frm.pMArray
   
   For i = 1 To tmpArray.ItemCount
      ReDim pdata(0 To COL.count) As String
      If val(tmpArray(i, COL.CHK)) = 0 Then GoTo NEXT_LOOP
      For j = 0 To COL.count - 1
         pdata(j) = tmpArray(i, j)
      Next j
      
      mCArray.Add pdata
NEXT_LOOP:
   Next i
   mCGridEx.Rebind

   Call OnSendAmtChange
   Call OnGridChange
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBBAdddetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS229t
   Dim pdata() As String
   Dim pBankTransId() As Variant
   Dim i As Long
      
   Set frm = New frmACCS229t
    
   If mCArrayBookBank.ItemCount > 0 Then
      ReDim pBankTransId(mCArrayBookBank.ItemCount) As Variant
      For i = 1 To mCArrayBookBank.ItemCount
         pBankTransId(i - 1) = mCArrayBookBank(i, COL_BOOKBANK.BANK_TRANS_ID)
      Next i
   Else
      ReDim pBankTransId(0) As Variant
   End If
   
   frm.P_SELECTED_ARRAY = pBankTransId
   frm.P_BUDGET_YEAR = txtBudgetYear.Text
   frm.P_ORG_ID = gUser.ORG_ID
   frm.Show vbModal
      
   If frm.P_SELECT_CANCEL Then GoTo BEFORE_EXIT
   ReDim pdata(0 To COL_BOOKBANK.count) As String
   pdata(COL_BOOKBANK.BANK_TRANS_ID) = frm.P_BANK_TRANS_ID
   pdata(COL_BOOKBANK.DPS_RCP_ID) = frm.P_RCP_ID
   pdata(COL_BOOKBANK.DPS_INT_AMT) = frm.P_TRANS_AMT
   pdata(COL_BOOKBANK.DPS_INT_SEQ_NO) = frm.P_INS_SEQ_NO
   pdata(COL_BOOKBANK.SEND_BOOK_BANK_ID) = frm.P_BOOK_BANK_ID
   pdata(COL_BOOKBANK.SEND_BOOK_BANK_NAME) = frm.P_BOOK_BANK_NAME
   pdata(COL_BOOKBANK.SEND_BOOK_BANK_NO) = frm.P_BOOK_BANK_NO
   pdata(COL_BOOKBANK.DPS_RCP_NO) = frm.P_RCP_NO
   mCArrayBookBank.Add pdata

   mCGridEXBookBank.Rebind

   Call OnSendAmtChange
   Call OnGridChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBBAdddetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub ClearControlDetail()
'On Error GoTo ErrHandle
'
'   cboBookBank.listindex = -1
'   optSeq1.value = False
'   optSeq2.value = False
'   txtDpsIntAmt.Text = ""
'   txtBookBankNo.Text = ""
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ClearControlDetail")
'   err.Raise gErrhandler.LastErrNo, "ClearControlDetail", gErrhandler.LastErrMsg
'End Sub

Private Sub SetDefaultControlDetail()
On Error GoTo ErrHandle
   
 If iMode = Add Then
      If mCArrayBookBank.ItemCount > 0 Then
         cmdBBDeleteDetail.Visible = True
         cmdBBDeleteDetail.Enabled = True
      Else
         cmdBBDeleteDetail.Visible = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControlDetail")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControlDetail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdBBCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Row As Long
   
   Row = grdBookBank.Row
   
   Call SetImodeDetail(Ready)
   mLock.UnlockUI
   If grdBookBank.EditMode Then grdBookBank.SetFocus
   Call FocusGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBBCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateDetailRevenue14() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim chkSeq As Boolean
   Dim seq As String
   
   
'   If Not AccValidate_Lengh(cboBookBank.Text, "ชื่อบัญชีธนาคาร", 1, 250, True) Then
'      mLock.UnlockUI
'      If ChkSetFocus(cboBookBank) Then cboBookBank.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
'   cboBookBank.listindex = GetListIndexByText(cboBookBank)
'   If cboBookBank.listindex < 0 Then
'      MsgBox GetMsg(Invalid_Data, "ชื่อบัญชีธนาคาร"), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      cboBookBank.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
'   If Not optSeq1.value And Not optSeq2.value Then
'      MsgBox GetMsg(Missing_Data, "ดอกเบี้ยงวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      optSeq1.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
'   If Not AccValidate_Lengh(txtDpsIntAmt.Text, "จำนวนเงิน", 1, 250, True) Then
'      mLock.UnlockUI
'      txtDpsIntAmt.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If StrToDbl(txtDpsIntAmt.Text) <= 0 Then
'      MsgBox GetMsg(Invalid_Data, "จำนวนเงิน", " [ต้องมีค่ามากกว่า 0]"), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      txtDpsIntAmt.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If optSeq1.value Then
'      seq = "1"
'      chkSeq = True
'   Else
'      seq = "2"
'      chkSeq = False
'   End If
   
'   For i = 1 To mCArrayBookBank.ItemCount
'      If ImodeDetail = edit And grdBookBank.row = i Then GoTo NEXT_LOOP
'      With mCArrayBookBank
'         If .data(i, COL_BOOKBANK.SEND_BOOK_BANK_NAME) = cboBookBank.Text _
'            And .data(i, COL_BOOKBANK.DPS_INT_SEQ_NO) = seq Then
'
'            MsgBox GetMsg(Duplicate_Data, "บัญชี " & cboBookBank.Text & " ดอกเบี้ยงวดที่ " & IIf(optSeq1.value, "1 ", "2 ")), vbExclamation, MSG_TITLE_EXCLAMATION
'            mLock.UnlockUI
'            If ChkSetFocus(cboBookBank) Then cboBookBank.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'
'         If seq = "2" And .data(i, COL_BOOKBANK.DPS_INT_SEQ_NO) = "1" And .data(i, COL_BOOKBANK.SEND_BOOK_BANK_NAME) = cboBookBank.Text Then chkSeq = True
'
'      End With
'NEXT_LOOP:
'   Next i
   
'   If Not chkSeq Then
'      MsgBox GetMsg(Invalid_Data, "ดอกเบี้ยงวดที่", " [ต้องมีงวดที่ 1 ก่อน]"), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      optSeq2.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   
   ValidateDetailRevenue14 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailRevenue14")
   err.Raise gErrhandler.LastErrNo, "ValidateDetailRevenue14", gErrhandler.LastErrMsg
End Function

Private Function addDetail() As Boolean
On Error GoTo ErrHandle
   Dim Row As Long
   Dim pdata() As String
   
   If ImodeDetail = Add Then
'      row = cboBookBank.listindex + 1
      ReDim pdata(0 To COL_BOOKBANK.count) As String
'      pData(COL_BOOKBANK.DPS_INT_AMT) = txtDpsIntAmt.Text
'      pData(COL_BOOKBANK.DPS_INT_SEQ_NO) = IIf(optSeq1.value, "1", 2)
      pdata(COL_BOOKBANK.SEND_BOOK_BANK_ID) = mDataBookBank(Row, COL_BOOK_BANK.BOOK_BANK_ID)
      pdata(COL_BOOKBANK.SEND_BOOK_BANK_NAME) = mDataBookBank(Row, COL_BOOK_BANK.BOOK_BANK_NAME)
'      pData(COL_BOOKBANK.SEND_BOOK_BANK_NO) = txtBookBankNo.Text
      mCArrayBookBank.Add pdata
   Else
      With mCArrayBookBank
'         row = cboBookBank.listindex + 1
'         .data(grdBookBank.row, COL_BOOKBANK.DPS_INT_AMT) = txtDpsIntAmt.Text
         
'         .data(grdBookBank.row, COL_BOOKBANK.DPS_INT_SEQ_NO) = IIf(optSeq1.value, "1", 2)
         .data(grdBookBank.Row, COL_BOOKBANK.SEND_BOOK_BANK_ID) = mDataBookBank(Row, COL_BOOK_BANK.BOOK_BANK_ID)
         .data(grdBookBank.Row, COL_BOOKBANK.SEND_BOOK_BANK_NAME) = mDataBookBank(Row, COL_BOOK_BANK.BOOK_BANK_NAME)
'         .data(grdBookBank.row, COL_BOOKBANK.SEND_BOOK_BANK_NO) = txtBookBankNo.Text
      End With
   End If
   mCGridEXBookBank.Rebind
   addDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDetail")
   err.Raise gErrhandler.LastErrNo, "AddDetail", gErrhandler.LastErrMsg
End Function

Private Sub cmdBBDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Row As Long
   Row = grdBookBank.Row
   
   If Row < 1 Then GoTo BEFORE_EXIT
   
   If MsgBox(GetMsg(Delete_Data_Confirm, Frame(1).Caption), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   mCArrayBookBank.Remove (Row)
   mCGridEXBookBank.Rebind
   
   grdBookBank.Row = IIf(Row > mCArrayBookBank.ItemCount, mCArrayBookBank.ItemCount, Row)
   
   Call OnSendAmtChange
   Call OnGridChange
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBBDeleteDetail_Click")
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
      Call SetIMode(Initial)
   Else
      Call GetData
   End If
   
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

Private Sub cmdCreditorAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpArray As CgrdArray
   Dim frm As frmACCS252
   Dim pdata() As String
   Dim i As Long
   Dim j As Long
   

   If Not AccValidate_Lengh(txtDocTypeName.Text, "ประเภทรายรับที่นำส่ง", 1, 250, True) Then
      mLock.UnlockUI
      cmdDocType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmACCS252
   Set tmpArray = New CgrdArray
   
   Call CloneCGridArray(mCArrayCreditor, tmpArray)
   Set frm.pSelectArray = tmpArray
   
   frm.pBudgetYear = txtBudgetYear.Text
   frm.pDocTypeName = txtDocTypeName.Text
   frm.pRevenueTypeId = txtDocTypeName.tag
   frm.Show vbModal
      
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   Set tmpArray = frm.pMArray
   
   For i = 1 To tmpArray.ItemCount
      ReDim pdata(0 To COL.count) As String
      If val(tmpArray(i, COL_CREDITOR.CHK)) = 0 Then GoTo NEXT_LOOP
      For j = 0 To COL_CREDITOR.count - 1
         pdata(j) = tmpArray(i, j)
      Next j
        
      mCArrayCreditor.Add pdata
NEXT_LOOP:
   Next i
   mcGridEXCreditor.Rebind

   Call OnSendAmtChange
   Call OnGridChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCreditorAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCreditorDel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 
   Dim Row As Long
   Row = grdCreditor.Row
   
   If Row < 1 Then GoTo BEFORE_EXIT
   
   If MsgBox(GetMsg(Delete_Data_Confirm, Frame(2).Caption), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
      
   mCArrayCreditor.Remove (Row)
   mcGridEXCreditor.Rebind
   
   grdCreditor.Row = IIf(Row > mCArrayCreditor.ItemCount, mCArrayCreditor.ItemCount, Row)
   
   Call OnSendAmtChange
   Call OnGridChange
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCreditorDel_Click")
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

   If MsgBox(GetMsg(Confirmation, cmdDelete.Caption), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   If Not A2_CancelSendTreasury Then GoTo BEFORE_EXIT
   
   Call GetData
   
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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 
   Dim Row As Long
   Row = grdData.Row
   
   If Row < 1 Then GoTo BEFORE_EXIT
   
   If MsgBox(GetMsg(Delete_Data_Confirm, Frame(0).Caption), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Remove (Row)
   mCGridEx.Rebind
   
   grdData.Row = IIf(Row > mCArray.ItemCount, mCArray.ItemCount, Row)
   
   Call OnSendAmtChange
   Call OnGridChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A204"
         frm2.P_DOC_ID = txtSendTresuryNo.tag
         frm2.P_SERVICE_OPTION = frm.serviceOption
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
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

Private Sub cmdDocType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim jrBudgetYear As String
   Dim frm As frmACCS224d
   Set frm = New frmACCS224d
   
'   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
'      mLock.UnlockUI
'      txtBudgetYear.SetFocus
'      GoTo BEFORE_EXIT
'   End If
    If Not AccValidate_Date(mskDate(0).Text, lblPayInDate.Caption, True, True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   jrBudgetYear = GetBudgetYear(mskDate(0).Text)
   
   frm.pSendFlag = "Y"
   frm.pServiceOption = "2"
   frm.pBudgetYear = jrBudgetYear 'txtBudgetYear.Text
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   txtDocTypeName.Text = frm.pDocTypeName
   txtDocTypeName.tag = frm.pRevenueTypeId
   Call initGrid
   
BEFORE_EXIT:
   Call OnCmdDocTypeChange
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cmdEdit_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'
'   Call SetIMode(edit)
'   mLock.UnlockUI
'   If cmdDocType.Enabled Then cmdDocType.SetFocus
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim reqGF15 As Boolean
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   If Not AccValidate_Lengh(txtBudgetYear.Text, lblLocation.Caption, 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtDocTypeName.Text, lblReiptType.Caption, 1, 250, True) Then
      mLock.UnlockUI
      cmdDocType.SetFocus
      GoTo BEFORE_EXIT
   End If

'เกินวันที่ปัจจุบันไม่ได้ และ
'1. น้อยกว่าวันที่ใบเสร็จรับเงินไม่ได้
'2. น้อยกว่าวันที่นำฝากเงินไม่ได้ (กรณีรับชำระเป็นเช็ค แล้วพี่หลิวเอาเช็คไปฝาก)

   If Not AccValidate_Date(mskDate(0), lblPayInDate.Caption, True, True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date(mskDate(1), lblRoDate.Caption, True, True) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtPayInNo.Text, lblPayIn_NO.Caption, 16, 16, True) Then
      mLock.UnlockUI
      txtPayInNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtDepositId.Text, lblMoney.Caption, 5, 5, True) Then
      mLock.UnlockUI
      txtDepositId.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboSenderName.Text, lblReceiptUser.Caption, 1, 100, True) Then
      mLock.UnlockUI
      cboSenderName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtSenderPos.Text, "ตำแหน่งผู้บันทึก", 1, 100, True) Then
      mLock.UnlockUI
      txtSenderPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtGfRefNo.Text, "เลขที่อ้างอิง", 10, 10, True) Then
      mLock.UnlockUI
      txtGfRefNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateGF(txtGF10No.Text, "10") Then
      mLock.UnlockUI
      txtGF10No.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not ValidateGF(txtGF16NO.Text, "16") Then
      mLock.UnlockUI
      txtGF16NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateGF(txtGF13No.Text, "13") Then
      mLock.UnlockUI
      txtGF13No.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If gUser.IsOrgCenter Then
      reqGF15 = False
   Else
      reqGF15 = True
   End If
   
   If Not ValidateGF(txtGF15NO.Text, "15", reqGF15) Then
      mLock.UnlockUI
      txtGF15NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDetailField Then GoTo BEFORE_EXIT
   Call cls.AddCombo(cboSenderName)
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidatePayInDate(recDate As String, chqDate As String, Optional req As Boolean = False) As Boolean
On Error GoTo ErrHandle
      
'   Pay in Date
   If Not AccValidate_Date(mskDate(0), lblPayInDate.Caption, req, True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If DateCompare(recDate, mskDate(0).Text) < 0 Then
      MsgBox "ข้อมูล" & lblPayInDate.Caption & " น้อยกว่า วันที่ใบเสร็จรับเงิน โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chqDate <> "" Then
        If DateCompare(chqDate, mskDate(0).Text) < 0 Then
           MsgBox "ข้อมูล" & lblPayInDate.Caption & " น้อยกว่า วันที่นำฝากเช็ค/โอนเงิน โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
           mLock.UnlockUI
           mskDate(0).SetFocus
           GoTo BEFORE_EXIT
        End If
   End If
   
'   Ro Date
   If Not AccValidate_Date(mskDate(1), lblRoDate.Caption, req, True) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Date_FromTo(recDate, mskDate(1).Text, lblPayInDate.Caption, lblRoDate.Caption, req) Then
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(mskDate(0).Text, mskDate(1).Text) < 0 Then
      MsgBox "ข้อมูล" & lblRoDate.Caption & " น้อยกว่า " & lblPayInDate.Caption & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidatePayInDate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidatePayInDate")
   err.Raise gErrhandler.LastErrNo, "ValidatePayInDate", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailField() As Boolean
On Error GoTo ErrHandle
    Dim i As Long
      
   If txtDocTypeName.tag = "14" Then
      
      If mCArrayBookBank.ItemCount <= 0 Then
         MsgBox "กรุณาระบุ " & Frame(1).Caption & " อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdBBAdddetail.Enabled And cmdBBAdddetail.Visible Then
            cmdBBAdddetail.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else
   
   
      If txtDocTypeName.tag = SEND_TYPE_CREDITOR Then
      
         If mCArrayCreditor.ItemCount <= 0 Then
           MsgBox "กรุณาระบุ " & Frame(2).Caption & " อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cmdCreditorAdd.Enabled Then
               cmdCreditorAdd.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         For i = 1 To mCArrayCreditor.ItemCount
            If Not AccValidate_Date_Compare(mskDate(0).Text, mCArrayCreditor(i, COL_CREDITOR.CRT_BAIL_RE_DATE), lblPayInDate.Caption, " วันที่ยึดเงินประกัน ", DATECMP_LESSER) Then
               mLock.UnlockUI
               mskDate(0).SetFocus
               grdCreditor.Row = i
               GoTo BEFORE_EXIT
            End If
            If Not AccValidate_Date_Compare(mskDate(1).Text, mCArrayCreditor(i, COL_CREDITOR.CRT_BAIL_RE_DATE), lblRoDate.Caption, " วันที่ยึดเงินประกัน ", DATECMP_LESSER) Then
               mLock.UnlockUI
               mskDate(1).SetFocus
               grdCreditor.Row = i
               GoTo BEFORE_EXIT
            End If
         Next i
         
      ElseIf txtDocTypeName.tag = SEND_TYPE_EMP Then
      
         If mCArrayEmp.ItemCount <= 0 Then
           MsgBox "กรุณาระบุ " & Frame(3).Caption & " อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cmdEmpAdd.Enabled Then
               cmdEmpAdd.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         For i = 1 To mCArrayEmp.ItemCount
            If Not AccValidate_Date_Compare(mskDate(0).Text, mCArrayEmp(i, COL_EMP.EMP_BAIL_RE_DATE), lblPayInDate.Caption, " วันที่ยึดเงินประกัน ", DATECMP_LESSER) Then
               mLock.UnlockUI
               mskDate(0).SetFocus
               grdEmp.Row = i
               GoTo BEFORE_EXIT
            End If
            If Not AccValidate_Date_Compare(mskDate(1).Text, mCArrayEmp(i, COL_EMP.EMP_BAIL_RE_DATE), lblRoDate.Caption, " วันที่ยึดเงินประกัน ", DATECMP_LESSER) Then
               mLock.UnlockUI
               mskDate(1).SetFocus
               grdEmp.Row = i
               GoTo BEFORE_EXIT
            End If
         Next i
      Else
      
         If mCArray.ItemCount <= 0 Then
           MsgBox "กรุณาระบุ " & Frame(0).Caption & " อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cmdAddDetail.Enabled Then
               cmdAddDetail.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         For i = 1 To mCArray.ItemCount
            If Not ValidatePayInDate(mCArray(i, COL.RCP_DATE), mCArray(i, COL.TRANS_DATE), True) Then
               mLock.UnlockUI
'               mskDate(0).SetFocus
               grdData.Row = i
               GoTo BEFORE_EXIT
            End If
         Next i
      End If

      
   End If
   
   ValidateDetailField = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailField")
   err.Raise gErrhandler.LastErrNo, "ValidateDetailField", gErrhandler.LastErrMsg
End Function

Private Function ValidateGF(sData As String, rule As String, Optional require As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   If Not require And sData = "" Then
      ValidateGF = True
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(sData, "เลขที่ GF" & rule, 10, 10, require) Then
      GoTo BEFORE_EXIT
   End If
   
   If Mid$(sData, 1, 2) <> rule Then
      MsgBox GetMsg(Invalid_Data, "เลขที่ GF" & rule, " [ต้องขึ้นต้นด้วย " & rule & " ]"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   
   ValidateGF = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateGF")
   err.Raise gErrhandler.LastErrNo, "ValidateGF", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
  
   Call SetIMode(edit)
   
   mLock.UnlockUI
   If mskDate(0).Enabled Then mskDate(0).SetFocus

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

Private Sub cmdEmpAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 Dim tmpArray As CgrdArray
   Dim frm As frmACCS253
   Dim pdata() As String
   Dim i As Long
   Dim j As Long
   

   If Not AccValidate_Lengh(txtDocTypeName.Text, "ประเภทรายรับที่นำส่ง", 1, 250, True) Then
      mLock.UnlockUI
      cmdDocType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmACCS253
   Set tmpArray = New CgrdArray
   
   Call CloneCGridArray(mCArrayEmp, tmpArray)
   Set frm.pSelectArray = tmpArray
   
   frm.pBudgetYear = txtBudgetYear.Text
   frm.pDocTypeName = txtDocTypeName.Text
   frm.pRevenueTypeId = txtDocTypeName.tag
   frm.Show vbModal
      
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   Set tmpArray = frm.pMArray
   
   For i = 1 To tmpArray.ItemCount
      ReDim pdata(0 To COL_EMP.count) As String
      If val(tmpArray(i, COL_EMP.CHK)) = 0 Then GoTo NEXT_LOOP
      For j = 0 To COL_EMP.count - 1
         pdata(j) = tmpArray(i, j)
      Next j
        
      mCArrayEmp.Add pdata
NEXT_LOOP:
   Next i
   mcGridEXEmp.Rebind

   Call OnSendAmtChange
   Call OnGridChange
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEmpAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEmpDel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Row As Long
   Row = grdEmp.Row
   
   If Row < 1 Then GoTo BEFORE_EXIT
   
   If MsgBox(GetMsg(Delete_Data_Confirm, Frame(3).Caption), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
      
   mCArrayEmp.Remove (Row)
   mcGridEXEmp.Rebind
   
   grdEmp.Row = IIf(Row > mCArrayEmp.ItemCount, mCArrayEmp.ItemCount, Row)
   
   Call OnSendAmtChange
   Call OnGridChange
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEmpDel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReason_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS201_1
   Set frm = New frmACCS201_1
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frm.P_SEND_TREASURY_ID = txtSendTresuryNo.tag
   frm.P_BUDGET_YEAR = txtBudgetYear.Text
   frm.P_SEND_TREASURY_NO = txtSendTresuryNo.Text
   frm.P_RETURN_DATE = mReturnDate
   frm.P_RETURN_REASON = mReturnReason
   frm.P_ENABLE = False

   Load frm
   frm.Show vbModal
   If frm.P_CANCEL Then
      GoTo BEFORE_EXIT
   End If
  
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReason_Click")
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
      If Not A2_InsSendTreasury Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not A2_UpdSendTreasury Then GoTo BEFORE_EXIT
   End If
   
   Call GetData
   
   If gUser.ORG_CENTER = "N" Then
        If MsgBox(GetMsg(Confirmation, cmdSend.Caption), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
            If Not A2_SendCenter Then GoTo BEFORE_EXIT
            Call GetData
        Else
           GoTo BEFORE_EXIT
        End If
   End If
   
   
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

Private Sub OnCmdSearchClick()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS229s
   Set frm = New frmACCS229s
   
'   frm.P_REBENUETYPE_ID = txtDocTypeName.tag
   Load frm
   
   frm.Show vbModal
   
   If Not frm.P_SELECTED Then GoTo BEFORE_EXIT
   
   txtSendTresuryNo.Text = frm.P_REF_DOC_NO
   Call GetData
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdSearchClick")
   err.Raise gErrhandler.LastErrNo, "OnCmdSearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   Call OnCmdSearchClick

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

Private Sub cmdSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Confirmation, cmdSend.Caption), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   If Not A2_SendCenter Then GoTo BEFORE_EXIT
   
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSendTresuryNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdSearchClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSendTresuryNo_Click")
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
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdSend.tag = "SEND_CENTER"
   cmdDelete.tag = "CANCEL"
   cmdSearch.tag = "SEARCH"
   cmdSendTresuryNo.tag = "SEARCH"
   Call InitForm_Style(Me, True, True)
   Call SetUI

  If bFrom251 And bSendTreasuryNo <> "" Then
      txtSendTresuryNo.Text = bSendTreasuryNo
      Call A2_GetSendTreasury
      Call GetData
   End If
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(Index).Enabled Then mskDate(Index).SetFocus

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

   If bFrom251 Then
      frmACCS251.FrmMainMenu = bFromM201
      Call Openform_Child(frmACCS251)
   End If
   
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

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle

   txtSendTresuryNo.Locked = bVal
   cmdSendTresuryNo.Enabled = Not bVal And cBoolTag(cmdSendTresuryNo.tag)
      
   txtBudgetYear.Locked = Not bVal
   cmdDocType.Enabled = bVal
   mskDate(0).Enabled = bVal
   cmdDate(0).Enabled = bVal
   mskDate(1).Enabled = bVal
   cmdDate(1).Enabled = bVal
   txtPayInNo.Locked = Not bVal
   txtDepositId.Locked = Not bVal
   cboSenderName.Enabled = bVal
   txtSenderPos.Locked = Not bVal
   txtGfRefNo.Locked = Not bVal
   txtGF10No.Locked = Not bVal
   txtGF16NO.Locked = Not bVal
   txtGF13No.Locked = Not bVal
   txtGF15NO.Locked = Not bVal
   grdData.Enabled = bVal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub

Private Sub EnableControlDetail(bVal As Boolean)
On Error GoTo ErrHandle
   
'   cboBookBank.Enabled = bVal
'   optSeq1.Enabled = bVal
'   optSeq2.Enabled = bVal
'   txtDpsIntAmt.Locked = Not bVal
'   grdBookBank.Enabled = Not bVal

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControlDetail")
   err.Raise gErrhandler.LastErrNo, "EnableControlDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetImodeDetail(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   ImodeDetail = sMode
   
   If sMode = Ready And mCArrayBookBank.ItemCount <= 0 Then sMode = Initial
   Select Case sMode
      Case Initial, accept
            If sMode = Initial Then
               cmdBBAdddetail.Visible = True
               cmdBBAdddetail.Enabled = True
               
               cmdAddDetail.Visible = True
               cmdAddDetail.Enabled = True
               
               cmdCreditorAdd.Visible = True
               cmdCreditorAdd.Enabled = True
               
               cmdEmpAdd.Visible = True
               cmdEmpAdd.Enabled = True
            Else
               cmdBBAdddetail.Visible = False
               cmdBBAdddetail.Enabled = False
               
               cmdAddDetail.Visible = False
               cmdAddDetail.Enabled = False
                              
               cmdCreditorAdd.Visible = False
               cmdCreditorAdd.Enabled = False
               
               cmdEmpAdd.Visible = False
               cmdEmpAdd.Enabled = False
               
               grdCreditor.Enabled = True
               grdBookBank.Enabled = True
               grdData.Enabled = True
            End If
            cmdCreditorDel.Visible = False
'            cmdBBEditdetail.Visible = False
            cmdBBDeleteDetail.Visible = False
'            cmdBBSave.Visible = False
'            cmdBBCancel.Visible = False
            cmdDeleteDetail.Visible = False
            cmdEmpDel.Visible = False
            Call EnableControlDetail(False)
            
      Case Add, edit
            If sMode = Add Then
               cmdBBAdddetail.Visible = True
               cmdBBAdddetail.Enabled = False
'               cmdBBEditdetail.Visible = False
               cmdBBDeleteDetail.Visible = False
'               cmdBBSave.Visible = True
'               cmdBBCancel.Visible = True
'               cmdBBSave.Enabled = True
'               cmdBBCancel.Enabled = True
               Call EnableControlDetail(True)
            Else
'               cmdBBEditdetail.Visible = False
               cmdBBAdddetail.Visible = False
               cmdBBDeleteDetail.Visible = False
'               cmdBBSave.Visible = False
'               cmdBBCancel.Visible = False
               Call EnableControlDetail(False)
            End If
      
      Case Ready
            cmdBBAdddetail.Visible = True
            cmdBBAdddetail.Enabled = True
            
'            cmdBBEditdetail.Visible = True
'            cmdBBEditdetail.Enabled = True
            
            cmdBBDeleteDetail.Visible = True
            cmdBBDeleteDetail.Enabled = True
            
'            cmdBBSave.Visible = False
'            cmdBBCancel.Visible = False
            
            cmdAddDetail.Visible = True
            cmdAddDetail.Enabled = True
            
            cmdDeleteDetail.Visible = True
            cmdDeleteDetail.Enabled = True
            
            cmdCreditorDel.Visible = True
            cmdCreditorDel.Enabled = True
            
            cmdEmpDel.Visible = True
            cmdEmpDel.Enabled = True
            
            Call EnableControlDetail(False)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetImodeDetail")
   err.Raise gErrhandler.LastErrNo, "SetImodeDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ResetField()
On Error GoTo ErrHandle
 Dim ctrl As control
   
   If txtDocTypeName.Text = "" Then GoTo BEFORE_EXIT
   
   For Each ctrl In Me.Controls
      If ctrl.name <> txtBudgetYear.name Then
         Call ClearControlData(ctrl)
      End If
   Next ctrl
   
    mCArray.Clear
   mCGridEx.Rebind
   
   mCArrayBookBank.Clear
   mCGridEXBookBank.Rebind
   
   lblStatus.Caption = ""
   txtDocTypeName.tag = ""
   mStatus = ""
   mReceiveFlag = ""
   Call OnCmdDocTypeChange
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ResetField")
   err.Raise gErrhandler.LastErrNo, "ResetField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional bClearHeader As Boolean = False)
On Error GoTo ErrHandle
   Dim ctrl As control
   
   For Each ctrl In Me.Controls

      If ctrl.name <> txtSendTresuryNo.name Then
         Call ClearControlData(ctrl)
      Else
         If bClearHeader Then Call ClearControlData(ctrl)
      End If
      
   Next ctrl
   
   
   mCArrayCreditor.Clear
   mcGridEXCreditor.Rebind
   
   mCArrayEmp.Clear
   mcGridEXEmp.Rebind
   
   mCArray.Clear
   mCGridEx.Rebind
   
   mCArrayBookBank.Clear
   mCGridEXBookBank.Rebind
   
   lblStatus.Caption = ""
   txtDocTypeName.tag = ""
   mStatus = ""
   mReceiveFlag = ""
   Call OnCmdDocTypeChange
   If bClearHeader Then SetDefaultControl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub OnGridChange()
On Error GoTo ErrHandle
Dim bVal As Boolean
   
'   bVal = (iMode = Add) Or (iMode = edit)
   bVal = (iMode = Add)
   
   If mCArray.ItemCount > 0 Then
      cmdDeleteDetail.Visible = bVal
   Else
      cmdDeleteDetail.Visible = False
   End If
   
   If mCArrayCreditor.ItemCount > 0 Then
      cmdCreditorDel.Visible = bVal
   Else
      cmdCreditorDel.Visible = False
   End If
   
   If mCArrayEmp.ItemCount > 0 Then
      cmdEmpDel.Visible = bVal
   Else
      cmdEmpDel.Visible = False
   End If
   
   If mCArrayBookBank.ItemCount > 0 Then
      cmdBBDeleteDetail.Visible = bVal
   Else
      cmdBBDeleteDetail.Visible = False
'      cmdBBEditdetail.Visible = False
   End If
      
       
   If mCArrayBookBank.ItemCount = 0 And mCArray.ItemCount = 0 And mCArrayCreditor.ItemCount = 0 And mCArrayEmp.ItemCount = 0 Then
      cmdDocType.Enabled = (iMode = Add)
   Else
      cmdDocType.Enabled = False
   End If
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGridChange")
   err.Raise gErrhandler.LastErrNo, "OnGridChange", gErrhandler.LastErrMsg
End Sub

Private Sub SetIMode(sMode As Enum_ScrMode, Optional bClearHeader As Boolean = False)
On Error GoTo ErrHandle
   iMode = sMode
   
   Call SetMode(Me, iMode)
   
   Select Case iMode
      
      Case Initial
         Call ClearField(bClearHeader)
         Call EnableControl(False)
         Call SetImodeDetail(accept)
         Call OnCmdDocTypeChange
         cmdSend.Visible = False
         cmdReason.Visible = False
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case Add, edit
         If iMode = Add Then Call ClearField(True)
         Call EnableControl(True)
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
         If iMode = edit Then
            txtBudgetYear.Locked = True
            cmdDocType.Enabled = False
            Call SetImodeDetail(edit)
            If mReturnReason <> "" Then
                cmdReason.Visible = True
            Else
                 cmdReason.Visible = False
            End If
         Else
            Call SetImodeDetail(Initial)
         End If
         Call OnGridChange
         cmdSend.Visible = False
         
      Case Ready
         Call EnableControl(False)
         Call OnCmdDocTypeChange
         Call SetImodeDetail(accept)
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
         
   End Select
   
   If gUser.IsOrgCenter Then
         lblGF15.ForeColor = &H0&
   Else
       lblGF15.ForeColor = &HFF0000
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetIMode")
   err.Raise gErrhandler.LastErrNo, "SetIMode", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mCArray = Nothing
   Set mCArrayBookBank = Nothing
   Set mCGridEx = Nothing
   Set mCGridEXBookBank = Nothing
   Set mCGridEx = New CGridEX
   
   Set mcGridEXCreditor = Nothing
   Set mcGridEXEmp = Nothing
   Set mCArrayCreditor = Nothing
   
   Set mCArrayEmp = Nothing
   Set frmACCS229 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnCmdDocTypeChange()
On Error GoTo ErrHandle
   
   If txtDocTypeName.tag = "" Then
      Frame(0).Visible = False
      Frame(1).Visible = False
      Frame(2).Visible = False
      Frame(3).Visible = False
      cmdDocType.Enabled = (iMode = Add Or iMode = edit)
   ElseIf txtDocTypeName.tag <> "14" Then
      Frame(1).Visible = False
      If txtDocTypeName.tag = SEND_TYPE_CREDITOR Then
         Frame(0).Visible = False
         Frame(2).Visible = True
         Frame(3).Visible = False
      ElseIf txtDocTypeName.tag = SEND_TYPE_EMP Then
         Frame(0).Visible = False
         Frame(2).Visible = False
         Frame(3).Visible = True
      Else
         Frame(0).Visible = True
         Frame(2).Visible = False
         Frame(3).Visible = False
      End If
      
   ElseIf txtDocTypeName.tag = "14" Then
      Frame(2).Visible = False
      Frame(0).Visible = False
      Frame(1).Visible = True
      Frame(3).Visible = False
   End If
   Call SetImodeDetail(ImodeDetail)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdDocTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnCmdDocTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub grdBookBank_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FocusGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdBookBank_RowColChange")
   err.Raise gErrhandler.LastErrNo, "grdBookBank_RowColChange", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Call FocusGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnSendAmtChange()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim total As Double
   total = 0
   If txtDocTypeName.tag = "14" Then
   
      For i = 1 To mCArrayBookBank.ItemCount
         total = total + StrToDbl(mCArrayBookBank(i, COL_BOOKBANK.DPS_INT_AMT))
      Next i
   Else
      If txtDocTypeName.tag = SEND_TYPE_CREDITOR Then
         For i = 1 To mCArrayCreditor.ItemCount
            total = total + StrToDbl(mCArrayCreditor(i, COL_CREDITOR.CRT_AMT))
         Next i
      ElseIf txtDocTypeName.tag = SEND_TYPE_EMP Then
         For i = 1 To mCArrayEmp.ItemCount
            total = total + StrToDbl(mCArrayEmp(i, COL_EMP.EMP_AMT))
         Next i
      Else
         For i = 1 To mCArray.ItemCount
            total = total + StrToDbl(mCArray(i, COL.RCP_AMT))
         Next i
      End If
   End If
   
   
   txtSendTresuryAmt.Text = Format_Money(CStr(total))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnSendAmtChange")
   err.Raise gErrhandler.LastErrNo, "OnSendAmtChange", gErrhandler.LastErrMsg
End Sub

Private Function ShowLookUpJournal(Optional listOption As String = "1") As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim i As Long
   Dim sendAmt As Double
   Dim transAmt As Double
   Dim bankTransfAmt As Double
   Dim bankTransfAmtByBookBankTypeK As Double
   Dim duesAmt As Double
   Dim bookBankType As String
   Dim diAmt As Double
      
   sendAmt = 0
   transAmt = 0
   bankTransfAmt = 0
   bankTransfAmtByBookBankTypeK = 0
   duesAmt = 0
   diAmt = 0
   
   If txtDocTypeName.tag = "14" Then
      sendAmt = StrToDbl(txtSendTresuryAmt.Text)
      transAmt = 0
      bankTransfAmt = 0
      bankTransfAmtByBookBankTypeK = 0
      duesAmt = 0
   Else
      If txtDocTypeName.tag = SEND_TYPE_CREDITOR Then
         For i = 1 To mCArrayCreditor.ItemCount
            bankTransfAmt = 0
            bankTransfAmtByBookBankTypeK = 0
            duesAmt = 0
            
            If mCArrayCreditor(i, COL_CREDITOR.TRANS_FLAG) = "Y" Then
               transAmt = transAmt + StrToDbl(mCArrayCreditor(i, COL_CREDITOR.CRT_AMT))
            Else
               sendAmt = sendAmt + StrToDbl(mCArrayCreditor(i, COL_CREDITOR.CRT_AMT))
            End If
         Next i
      ElseIf txtDocTypeName.tag = SEND_TYPE_EMP Then
         bankTransfAmt = 0
         bankTransfAmtByBookBankTypeK = 0
         duesAmt = 0
         For i = 1 To mCArrayEmp.ItemCount
            If mCArrayEmp(i, COL_EMP.TRANS_FLAG) = "Y" Then
               transAmt = transAmt + StrToDbl(mCArrayEmp(i, COL_EMP.EMP_AMT))
            Else
               sendAmt = sendAmt + StrToDbl(mCArrayEmp(i, COL_EMP.EMP_AMT))
            End If
         Next i
      Else
         For i = 1 To mCArray.ItemCount
            If mCArray(i, COL.TRANS_FLAG) = "Y" Then
               transAmt = transAmt + StrToDbl(mCArray(i, COL.RCP_AMT))
            ElseIf mCArray(i, COL.BANK_TRANSF_FLAG) = "Y" Then
               bankTransfAmt = bankTransfAmt + StrToDbl(mCArray(i, COL.RCP_AMT))
               If Not gUser.IsOrgCenter Then
                  duesAmt = duesAmt + StrToDbl(mCArray(i, COL.DUES_AMT))
                  If mCArray(i, COL.BOOK_BANK_TYPE) = "K" Then
                     bankTransfAmtByBookBankTypeK = bankTransfAmtByBookBankTypeK + StrToDbl(mCArray(i, COL.RCP_AMT))
                  End If
               End If
            Else
               sendAmt = sendAmt + StrToDbl(mCArray(i, COL.RCP_AMT))
            End If
         Next i
      End If
   End If
   
   Set mClsJournal = New clsAccJournal
   
   mClsJournal.Initialize (A2_LstSendJR)
   
   Call mClsJournal.AddHeader(txtBudgetYear.Text, gUser.ORG_ID, "", "", "")
   'If Not gUser.IsOrgCenter Then Call mClsJournal.AddHeader(txtBudgetYear.Text, gUser.org_id, DateDMY2YMD(mskDate), "", "")
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LST_OPTION", listOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE", DateDMY2YMD(mskDate(0))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RO_DATE", DateDMY2YMD(mskDate(1))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", txtDocTypeName.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_NO", Trim$(txtSendTresuryNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_AMT", sendAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_AMT", transAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_TRANSF_AMT", bankTransfAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_TRANSF_AMT_BY_BOOK_BANK_TYPE_K", bankTransfAmtByBookBankTypeK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DUES_AMT", duesAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_TYPE", IIf(txtDocTypeName.tag <> "14", "R", "N")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   
   If txtDocTypeName.tag = "14" Then
      For i = 1 To mCArrayBookBank.ItemCount
         diAmt = StrToDbl(mCArrayBookBank(i, COL_BOOKBANK.DPS_INT_AMT))
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "DI_BOOK_BANK_ID", mCArrayBookBank(i, COL_BOOKBANK.SEND_BOOK_BANK_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DI_AMT", diAmt, i - 1) Then GoTo BEFORE_EXIT
      Next i
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "DI_CNT", mCArrayBookBank.ItemCount) Then GoTo BEFORE_EXIT
   
   If txtDocTypeName.tag = "1" Or txtDocTypeName.tag = "2" Then
      If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   
      For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArray(i, COL.RCP_ID), i - 1) Then GoTo BEFORE_EXIT
      Next i
   End If
   
   If Not mClsJournal.AddVar_A2_LstReceiptJR(pSASD) Then GoTo BEFORE_EXIT
   
   If IsShowLookupJournal Then If Not mClsJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   
   ShowLookUpJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookupJournal")
   err.Raise gErrhandler.LastErrNo, "ShowLookupJournal", gErrhandler.LastErrMsg
End Function

Private Function AddVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sendAmt As Double
Dim transAmt As Double

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", mCArrayBookBank.ItemCount) Then GoTo BEFORE_EXIT
   sendAmt = 0
   transAmt = 0
   If txtDocTypeName.tag = "14" Then
   
      If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", "0") Then GoTo BEFORE_EXIT
      For i = 1 To mCArrayBookBank.ItemCount
         If Not SASDAddVar_Array(gSaSc, pSASD, "BOOK_BANK_ID", mCArrayBookBank(i, COL_BOOKBANK.SEND_BOOK_BANK_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DPS_INT_SEQ_NO", mCArrayBookBank(i, COL_BOOKBANK.DPS_INT_SEQ_NO), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DPS_INT_AMT", Unformat_Money(mCArrayBookBank(i, COL_BOOKBANK.DPS_INT_AMT)), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "BANK_TRANS_ID", mCArrayBookBank(i, COL_BOOKBANK.BANK_TRANS_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArrayBookBank(i, COL_BOOKBANK.DPS_RCP_ID), i - 1) Then GoTo BEFORE_EXIT
      Next i
      sendAmt = StrToDbl(txtSendTresuryAmt.Text)
      transAmt = 0
   Else
      If txtDocTypeName.tag = SEND_TYPE_CREDITOR Then
         For i = 1 To mCArrayCreditor.ItemCount
            If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArrayCreditor(i, COL_CREDITOR.RCP_ID), i - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CHEQUE_ID", mCArrayCreditor(i, COL_CREDITOR.CHEQUE_ID), i - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CRT_BAIL_RE_ID", mCArrayCreditor(i, COL_CREDITOR.CRT_BAIL_RE_ID), i - 1) Then GoTo BEFORE_EXIT
            If mCArrayCreditor(i, COL_CREDITOR.TRANS_FLAG) = "Y" Then
               transAmt = transAmt + StrToDbl(mCArrayCreditor(i, COL_CREDITOR.CRT_AMT))
            Else
               sendAmt = sendAmt + StrToDbl(mCArrayCreditor(i, COL_CREDITOR.CRT_AMT))
            End If
         Next i
         If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", mCArrayCreditor.ItemCount) Then GoTo BEFORE_EXIT
      ElseIf txtDocTypeName.tag = SEND_TYPE_EMP Then
         For i = 1 To mCArrayEmp.ItemCount
            If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArrayEmp(i, COL_EMP.RCP_ID), i - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CHEQUE_ID", mCArrayEmp(i, COL_EMP.CHEQUE_ID), i - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "EMP_BAIL_RE_ID", mCArrayEmp(i, COL_EMP.EMP_BAIL_RE_ID), i - 1) Then GoTo BEFORE_EXIT
            If mCArrayEmp(i, COL_EMP.TRANS_FLAG) = "Y" Then
               transAmt = transAmt + StrToDbl(mCArrayEmp(i, COL_EMP.EMP_AMT))
            Else
               sendAmt = sendAmt + StrToDbl(mCArrayEmp(i, COL_EMP.EMP_AMT))
            End If
         Next i
         If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", mCArrayEmp.ItemCount) Then GoTo BEFORE_EXIT
      Else
         For i = 1 To mCArray.ItemCount
            If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArray(i, COL.RCP_ID), i - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, pSASD, "CHEQUE_ID", mCArray(i, COL.CHEQUE_ID), i - 1) Then GoTo BEFORE_EXIT
            If mCArray(i, COL.CHEQUE_ID) = "" Then sendAmt = sendAmt + StrToDbl(mCArray(i, COL.RCP_AMT))
            If mCArray(i, COL.TRANS_FLAG) = "Y" Then
               transAmt = transAmt + StrToDbl(mCArray(i, COL.RCP_AMT))
            Else
               sendAmt = sendAmt + StrToDbl(mCArray(i, COL.RCP_AMT))
            End If
         Next i
         If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_AMT", sendAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_AMT", transAmt) Then GoTo BEFORE_EXIT
      
'   If iMode <> edit Then
      If gUser.IsOrgCenter Then
         If IsShowLookupJournal Then If Not ShowLookUpJournal() Then GoTo BEFORE_EXIT
      Else
         If Not ShowLookUpJournal() Then GoTo BEFORE_EXIT
      End If
'   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_NAME", txtDocTypeName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_NO", txtSendTresuryNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_ID", txtSendTresuryNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", txtDocTypeName.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RO_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_NO", Trim$(txtPayInNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPOSIT_ID", Trim$(txtDepositId.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF_REF_NO", txtGfRefNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF10_NO", txtGF10No.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF16_NO", txtGF16NO.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF13_NO", txtGF13No.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF15_NO", txtGF15NO.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_AMT", UnFormat_Number(txtSendTresuryAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SENDER_NAME", Trim$(cboSenderName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SENDER_POS", Trim$(txtSenderPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_FLAG", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
'   If iMode <> edit Then
      If gUser.IsOrgCenter Then
         If IsShowLookupJournal Then If Not mClsJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
      Else
         If Not mClsJournal.AddVar_InsAcc(pSASD, (iMode = Add)) Then GoTo BEFORE_EXIT
      End If
'   End If

   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function A2_SendCenter() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
     

   Dim i As Long

   A2_SendCenter = False
   
   pSASD = gSaSc.SASDAlloc
    If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_NO", txtSendTresuryNo.Text) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_ID", txtSendTresuryNo.tag) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
    If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
      
    If Not modUtil.CallService(gSaSc, "A2_SendCenter", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
    If Not SASDShow_Return_Insert(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
  
    A2_SendCenter = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_SendCenter")
   err.Raise gErrhandler.LastErrNo, "A2_SendCenter", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdSendTreasury() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_UpdSendTreasury", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_UpdSendTreasury = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdSendTreasury")
   err.Raise gErrhandler.LastErrNo, "A2_UpdSendTreasury", gErrhandler.LastErrMsg
End Function

Private Function IsShowLookupJournal() As Boolean
On Error GoTo ErrHandle
   Dim transAmt As Double
   Dim bankTransfAmt As Double
   Dim bankTransfAmtByBookBankTypeK As Double
   Dim duesAmt As Double
   Dim sendAmt As Double
   Dim i As Long

   sendAmt = 0
   transAmt = 0
   bankTransfAmt = 0
   bankTransfAmtByBookBankTypeK = 0
   duesAmt = 0
   If txtDocTypeName.tag = "14" Then
      sendAmt = StrToDbl(txtSendTresuryAmt.Text)
      transAmt = 0
      bankTransfAmt = 0
      bankTransfAmtByBookBankTypeK = 0
      duesAmt = 0
   Else
      If txtDocTypeName.tag = SEND_TYPE_CREDITOR Then
         bankTransfAmt = 0
         bankTransfAmtByBookBankTypeK = 0
         duesAmt = 0
         For i = 1 To mCArrayCreditor.ItemCount
            If mCArrayCreditor(i, COL_CREDITOR.TRANS_FLAG) = "Y" Then
               transAmt = transAmt + StrToDbl(mCArrayCreditor(i, COL_CREDITOR.CRT_AMT))
            Else
               sendAmt = sendAmt + StrToDbl(mCArrayCreditor(i, COL_CREDITOR.CRT_AMT))
            End If
         Next i
      ElseIf txtDocTypeName.tag = SEND_TYPE_EMP Then
         bankTransfAmt = 0
         bankTransfAmtByBookBankTypeK = 0
         duesAmt = 0
         For i = 1 To mCArrayEmp.ItemCount
            If mCArrayEmp(i, COL_EMP.TRANS_FLAG) = "Y" Then
               transAmt = transAmt + StrToDbl(mCArrayEmp(i, COL_EMP.EMP_AMT))
            Else
               sendAmt = sendAmt + StrToDbl(mCArrayEmp(i, COL_EMP.EMP_AMT))
            End If
         Next i
      Else
         For i = 1 To mCArray.ItemCount
            If mCArray(i, COL.TRANS_FLAG) = "Y" Then
               transAmt = transAmt + StrToDbl(mCArray(i, COL.RCP_AMT))
            ElseIf mCArray(i, COL.BANK_TRANSF_FLAG) = "Y" Then
               bankTransfAmt = bankTransfAmt + StrToDbl(mCArray(i, COL.RCP_AMT))
               If Not gUser.IsOrgCenter Then
                  duesAmt = duesAmt + StrToDbl(mCArray(i, COL.DUES_AMT))
                  If mCArray(i, COL.BOOK_BANK_TYPE) = "K" Then
                     bankTransfAmtByBookBankTypeK = bankTransfAmtByBookBankTypeK + StrToDbl(mCArray(i, COL.RCP_AMT))
                  End If
               End If
            Else
               sendAmt = sendAmt + StrToDbl(mCArray(i, COL.RCP_AMT))
            End If
         Next i
      End If
   End If
   
   If gUser.IsOrgCenter And (sendAmt = 0 And bankTransfAmt = 0) Then
      IsShowLookupJournal = False
   Else
      IsShowLookupJournal = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsShowLookupJournal")
   err.Raise gErrhandler.LastErrNo, "IsShowLookupJournal", gErrhandler.LastErrMsg
End Function

Private Function A2_CancelSendTreasury() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   
   If Not ShowLookUpJournal("2") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_NO", txtSendTresuryNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_ID", txtSendTresuryNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", txtDocTypeName.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RO_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   If IsShowLookupJournal Then If Not mClsJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_CancelSendTreasury", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_CancelSendTreasury = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_CancelSendTreasury")
   err.Raise gErrhandler.LastErrNo, "A2_CancelSendTreasury", gErrhandler.LastErrMsg
End Function

Private Function A2_InsSendTreasury() As Boolean
On Error GoTo ErrHandle
     Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsSendTreasury", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   txtSendTresuryNo.Text = gSaSc.SASDGetValue(rcode, "SEND_TREASURY_NO")
   A2_InsSendTreasury = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsSendTreasury")
   err.Raise gErrhandler.LastErrNo, "A2_InsSendTreasury", gErrhandler.LastErrMsg
End Function

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then Call ResetField

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSendTresuryNo_Change()
On Error GoTo ErrHandle
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call SetIMode(Initial)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSendTresuryNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSendTresuryNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtSendTresuryNo.Text, "เลขที่เอกสารการนำส่ง", 1, 20, True) Then
      mLock.UnlockUI
      txtSendTresuryNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSendTresuryNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


