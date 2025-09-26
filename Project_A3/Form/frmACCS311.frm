VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS311 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7170
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7170
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelSend 
      Caption         =   "ยกเลิกนำฝาก"
      Height          =   375
      Left            =   5400
      TabIndex        =   102
      Top             =   6630
      Width           =   1320
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   101
      Top             =   6630
      Width           =   1320
   End
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   6760
      TabIndex        =   100
      Top             =   6630
      Width           =   1995
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4050
      TabIndex        =   45
      Top             =   6630
      Width           =   1320
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10365
      TabIndex        =   44
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   43
      Top             =   6630
      Width           =   1320
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6600
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11715
      Begin VB.Frame fraExpense 
         BackColor       =   &H00E8EFE0&
         Height          =   2475
         Left            =   60
         TabIndex        =   84
         Top             =   3630
         Width           =   11535
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   345
            Left            =   9870
            TabIndex        =   96
            Top             =   1700
            Width           =   1485
         End
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Left            =   2310
            TabIndex        =   86
            TabStop         =   0   'False
            Top             =   1710
            Width           =   4065
            _ExtentX        =   7170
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
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Left            =   1530
            TabIndex        =   87
            TabStop         =   0   'False
            Top             =   1710
            Width           =   765
            _ExtentX        =   1349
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
         Begin GridEX20.GridEX grdExpense 
            Height          =   1500
            Left            =   60
            TabIndex        =   85
            Top             =   150
            Width           =   11415
            _ExtentX        =   20135
            _ExtentY        =   2646
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            RowHeight       =   19
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmACCS311.frx":0000
            FormatStyle(2)  =   "frmACCS311.frx":015C
            FormatStyle(3)  =   "frmACCS311.frx":020C
            FormatStyle(4)  =   "frmACCS311.frx":02C0
            FormatStyle(5)  =   "frmACCS311.frx":0398
            FormatStyle(6)  =   "frmACCS311.frx":0450
            FormatStyle(7)  =   "frmACCS311.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS311.frx":0550
         End
         Begin EMS.SmartTextBox txtExpName 
            Height          =   315
            Left            =   1530
            TabIndex        =   90
            TabStop         =   0   'False
            Top             =   2070
            Width           =   4845
            _ExtentX        =   8546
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
         Begin EMS.SmartTextBox txtBudgetType 
            Height          =   315
            Left            =   7890
            TabIndex        =   92
            TabStop         =   0   'False
            Top             =   1710
            Width           =   1875
            _ExtentX        =   3307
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
         Begin EMS.SmartTextBox txtBudgetAmt 
            Height          =   315
            Left            =   7890
            TabIndex        =   94
            Top             =   2070
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label Label14 
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            Height          =   195
            Left            =   9645
            TabIndex        =   95
            Top             =   2130
            Width           =   375
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "จำนวนเงินคืน"
            Height          =   195
            Left            =   6690
            TabIndex        =   93
            Top             =   2130
            Width           =   1155
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ประเภทงบประมาณ"
            Height          =   195
            Left            =   6510
            TabIndex        =   91
            Top             =   1770
            Width           =   1335
         End
         Begin VB.Label Label10 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายการค่าใช้จ่าย"
            Height          =   195
            Left            =   240
            TabIndex        =   89
            Top             =   2130
            Width           =   1275
         End
         Begin VB.Label Label3 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสบัญชี"
            Height          =   195
            Left            =   780
            TabIndex        =   88
            Top             =   1770
            Width           =   735
         End
      End
      Begin VB.Frame fraRequestCheque 
         BackColor       =   &H00E8EFE0&
         Height          =   2475
         Left            =   60
         TabIndex        =   46
         Top             =   3630
         Visible         =   0   'False
         Width           =   11535
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Left            =   2055
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   330
            Width           =   1185
            _ExtentX        =   2090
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
         Begin EMS.SmartTextBox txtBank 
            Height          =   315
            Left            =   2055
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   735
            Width           =   4035
            _ExtentX        =   7117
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
         Begin EMS.SmartTextBox txtBranch 
            Height          =   315
            Left            =   7035
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   735
            Width           =   2145
            _ExtentX        =   3784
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
         Begin EMS.SmartTextBox txtChequeAmt 
            Height          =   315
            Left            =   7035
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   1155
            Width           =   1635
            _ExtentX        =   2884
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
         Begin EMS.SmartTextBox txtPayee 
            Height          =   315
            Left            =   2055
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   1155
            Width           =   4035
            _ExtentX        =   7117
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
         Begin EMS.SmartTextBox txtChequeDate 
            Height          =   315
            Left            =   4950
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   300
            Width           =   1140
            _ExtentX        =   2011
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
         Begin VB.Label Label12 
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            Height          =   195
            Left            =   8760
            TabIndex        =   67
            Top             =   1200
            Width           =   375
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ธนาคาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   66
            Top             =   795
            Width           =   975
         End
         Begin VB.Label lblBranch 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "สาขา "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6600
            TabIndex        =   65
            Top             =   795
            Width           =   375
         End
         Begin VB.Label lblTransAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "จำนวนเงิน "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6000
            TabIndex        =   64
            Top             =   1215
            Width           =   975
         End
         Begin VB.Label lblPayee 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "สั่งจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1470
            TabIndex        =   63
            Top             =   1215
            Width           =   435
         End
         Begin VB.Label lblChequeDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4530
            TabIndex        =   62
            Top             =   345
            Width           =   375
         End
         Begin VB.Label lblReiptType 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลขที่เช็คที่นำฝาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   48
            Top             =   360
            Width           =   1230
         End
      End
      Begin VB.Frame fraReturn 
         BackColor       =   &H00E8EFE0&
         Height          =   2475
         Left            =   60
         TabIndex        =   97
         Top             =   3630
         Width           =   11535
         Begin GridEX20.GridEX grdReturn 
            Height          =   2100
            Left            =   60
            TabIndex        =   98
            Top             =   240
            Width           =   11370
            _ExtentX        =   20055
            _ExtentY        =   3704
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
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
            FormatStyle(1)  =   "frmACCS311.frx":0728
            FormatStyle(2)  =   "frmACCS311.frx":0884
            FormatStyle(3)  =   "frmACCS311.frx":0934
            FormatStyle(4)  =   "frmACCS311.frx":09E8
            FormatStyle(5)  =   "frmACCS311.frx":0AC0
            FormatStyle(6)  =   "frmACCS311.frx":0B78
            ImageCount      =   0
            PrinterProperties=   "frmACCS311.frx":0C58
         End
      End
      Begin VB.Frame fraReceipt 
         BackColor       =   &H00E8EFE0&
         Height          =   2475
         Left            =   60
         TabIndex        =   49
         Top             =   3630
         Visible         =   0   'False
         Width           =   11535
         Begin EMS.SmartTextBox txtWageYear 
            Height          =   315
            Left            =   3420
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   270
            Width           =   705
            _ExtentX        =   1244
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
         Begin GridEX20.GridEX grdData 
            Height          =   1680
            Left            =   60
            TabIndex        =   53
            Top             =   660
            Width           =   11370
            _ExtentX        =   20055
            _ExtentY        =   2963
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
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
            FormatStyle(1)  =   "frmACCS311.frx":0E30
            FormatStyle(2)  =   "frmACCS311.frx":0F8C
            FormatStyle(3)  =   "frmACCS311.frx":103C
            FormatStyle(4)  =   "frmACCS311.frx":10F0
            FormatStyle(5)  =   "frmACCS311.frx":11C8
            FormatStyle(6)  =   "frmACCS311.frx":1280
            ImageCount      =   0
            PrinterProperties=   "frmACCS311.frx":1360
         End
         Begin EMS.SmartTextBox txtReceiptTotalAmt 
            Height          =   315
            Left            =   5925
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   270
            Width           =   1965
            _ExtentX        =   3466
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtWageMonth 
            Height          =   315
            Left            =   2070
            TabIndex        =   73
            TabStop         =   0   'False
            Top             =   270
            Width           =   1095
            _ExtentX        =   1931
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
         Begin VB.Label Label7 
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            Height          =   195
            Left            =   7995
            TabIndex        =   56
            Top             =   330
            Width           =   375
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รวมเงินส่งคืน"
            Height          =   195
            Left            =   4890
            TabIndex        =   55
            Top             =   330
            Width           =   945
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "/"
            Height          =   195
            Left            =   3240
            TabIndex        =   51
            Top             =   330
            Width           =   75
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เดือน/ปี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1380
            TabIndex        =   50
            Top             =   330
            Width           =   570
         End
      End
      Begin EMS.SmartTextBox txtTotalDocAmt 
         Height          =   315
         Left            =   2145
         TabIndex        =   74
         TabStop         =   0   'False
         Top             =   2775
         Width           =   1635
         _ExtentX        =   2884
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
      Begin VB.CommandButton cmdRequest 
         Caption         =   "..."
         Height          =   320
         Left            =   3810
         TabIndex        =   70
         Top             =   2430
         Width           =   375
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   2235
         Left            =   120
         TabIndex        =   12
         Top             =   150
         Width           =   11415
         Begin VB.CommandButton cmdSendNo 
            Caption         =   "..."
            Height          =   300
            Left            =   4110
            TabIndex        =   14
            Top             =   60
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   3165
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   420
            Width           =   375
         End
         Begin EMS.SmartTextBox txtSendAmt 
            Height          =   315
            Left            =   8730
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   1860
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtGF12No 
            Height          =   315
            Left            =   8730
            TabIndex        =   16
            Top             =   780
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   10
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
            TabIndex        =   17
            Top             =   780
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
            TabIndex        =   18
            Top             =   780
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtGF16No 
            Height          =   315
            Left            =   8730
            TabIndex        =   19
            Top             =   1140
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   10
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
         Begin EMS.SmartTextBox txtGF01BDNo 
            Height          =   315
            Left            =   8730
            TabIndex        =   20
            Top             =   420
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   10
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
         Begin EMS.SmartTextBox txtSendNo 
            Height          =   315
            Left            =   2010
            TabIndex        =   21
            Top             =   60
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
            Left            =   2025
            TabIndex        =   22
            Top             =   420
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
         Begin EMS.SmartTextBox txtGF01BENo 
            Height          =   315
            Left            =   8730
            TabIndex        =   23
            Top             =   1500
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   10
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
            TabIndex        =   24
            Top             =   1140
            Width           =   3510
            _ExtentX        =   6191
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
            TabIndex        =   25
            Top             =   1500
            Width           =   3510
            _ExtentX        =   6191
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
            Left            =   8730
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   60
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
            Left            =   5670
            TabIndex        =   27
            Top             =   60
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
         Begin VB.Label lblPayIn_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบนำฝาก (Pay in)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   300
            TabIndex        =   41
            Top             =   840
            Width           =   1605
         End
         Begin VB.Label lblSendMoney 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่นำฝาก"
            Height          =   195
            Left            =   7275
            TabIndex        =   40
            Top             =   1920
            Width           =   1350
         End
         Begin VB.Label lblGF12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ GF12"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7845
            TabIndex        =   39
            Top             =   840
            Width           =   780
         End
         Begin VB.Label lblDepositId 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเงินฝาก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4770
            TabIndex        =   38
            Top             =   840
            Width           =   840
         End
         Begin VB.Label lblGF16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ GF16"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7845
            TabIndex        =   37
            Top             =   1200
            Width           =   780
         End
         Begin VB.Label lblPayInDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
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
            TabIndex        =   36
            Top             =   480
            Width           =   1560
         End
         Begin VB.Label lblDoc_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารการนำส่ง"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   390
            TabIndex        =   35
            Top             =   120
            Width           =   1515
         End
         Begin VB.Label lblGF01BD 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "(BD) เลขที่ GF01"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7485
            TabIndex        =   34
            Top             =   480
            Width           =   1140
         End
         Begin VB.Label lblGF01BE 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "(BE) เลขที่ GF01"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7500
            TabIndex        =   33
            Top             =   1560
            Width           =   1125
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   10800
            TabIndex        =   32
            Top             =   1920
            Width           =   375
         End
         Begin VB.Label lblSenderName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1170
            TabIndex        =   31
            Top             =   1200
            Width           =   735
         End
         Begin VB.Label lblSenderPos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   765
            TabIndex        =   30
            Top             =   1560
            Width           =   1140
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสศูนย์ต้นทุน"
            Height          =   195
            Left            =   7545
            TabIndex        =   29
            Top             =   120
            Width           =   1080
         End
         Begin VB.Label lblBudgetYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4740
            TabIndex        =   28
            Top             =   120
            Width           =   870
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   450
         Left            =   90
         TabIndex        =   3
         Top             =   6090
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   4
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
            TabIndex        =   5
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
            TabIndex        =   6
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
            TabIndex        =   7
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   11
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   10
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2790
            TabIndex        =   9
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
            TabIndex        =   8
            Top             =   120
            Width           =   435
         End
      End
      Begin EMS.SmartTextBox txtRequestNo 
         Height          =   315
         Left            =   2145
         TabIndex        =   68
         Top             =   2430
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16711680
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtRequestName 
         Height          =   315
         Left            =   5820
         TabIndex        =   71
         TabStop         =   0   'False
         Top             =   2430
         Width           =   4035
         _ExtentX        =   7117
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
      Begin EMS.SmartTextBox txtPaidAmt 
         Height          =   315
         Left            =   5820
         TabIndex        =   77
         TabStop         =   0   'False
         Top             =   2775
         Width           =   1635
         _ExtentX        =   2884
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
      Begin EMS.SmartTextBox txtRemainAmt 
         Height          =   315
         Left            =   9180
         TabIndex        =   79
         TabStop         =   0   'False
         Top             =   2775
         Width           =   1635
         _ExtentX        =   2884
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
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   405
         Left            =   90
         TabIndex        =   83
         Top             =   3210
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   714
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
      Begin VB.Label lblStatus 
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ : "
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
         Height          =   255
         Left            =   8520
         TabIndex        =   99
         Top             =   3270
         Width           =   3015
      End
      Begin VB.Label Label22 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   10980
         TabIndex        =   82
         Top             =   2835
         Width           =   375
      End
      Begin VB.Label Label21 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   7560
         TabIndex        =   81
         Top             =   2835
         Width           =   375
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "คงเหลือ"
         Height          =   225
         Left            =   8190
         TabIndex        =   80
         Top             =   2820
         Width           =   825
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่จ่ายจริง"
         Height          =   225
         Left            =   4290
         TabIndex        =   78
         Top             =   2820
         Width           =   1485
      End
      Begin VB.Label Label18 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   3840
         TabIndex        =   76
         Top             =   2835
         Width           =   375
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่ขอเบิก"
         Height          =   225
         Left            =   690
         TabIndex        =   75
         Top             =   2820
         Width           =   1365
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ขอเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5160
         TabIndex        =   72
         Top             =   2490
         Width           =   570
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงฎีกาเลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   990
         TabIndex        =   69
         Top             =   2490
         Width           =   1050
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   1
      Top             =   6630
      Width           =   1320
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10365
      TabIndex        =   0
      Top             =   6630
      Width           =   1320
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2700
      TabIndex        =   42
      Top             =   6630
      Width           =   1320
   End
End
Attribute VB_Name = "frmACCS311"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS311"
Private Const SCREEN_ID = "ACCS311"
Private Const TITLE_NAME = "บันทึกนำฝากเงินเบิกเกิน"

Private Const FRM311_INSERT As String = "I"
Private Const FRM311_CANCEL As String = "C"

Private Const C_MAP_ACC_CODE_SALARAY As String = "M670/1"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mCArrayReturn As CgrdArray
Private mCGridExReturn As CGridEX

Private mCArrayExpense As CgrdArray
Private mCGridEXExpense As CGridEX

Private mCArrayJournal As CgrdArray
Private mClsJr As clsAccJournal

Private mReqID As String
Private mTotalReqAmt As Double
Private mChequeAmt As Double
Private mChequeID As String
Private mSendId As String
Private mDocOrgID As String
Private mStatus As String
Private jr_budget_year As String

Private mMode As Enum_ScrMode
Private tab2Show As String

Private Enum COL
   SEQUENCE = 0
   RCP_NO
   EMP_NAME
   EMP_POS
   SALARY_AMT
   RCP_AMT
   RCP_ID
   REQ_NO
   REQ_NAME
   STP_YEAR
   STP_MONTH
   STP_COUNT
End Enum

Private Enum RT_COL
   RT_SEQ = 0
   RT_RCP_ID
   RT_RCP_DATE
   RT_RCP_NO
   DISPENSER_NAME
   PAY_TYPE
   PAY_TYPE_DESC
   RT_RCP_AMT
   RT_COUNT
End Enum

Private Enum COL_EXPENSE
   SEQUENCE = 0
   acc_code
   ACC_NAME
   EXP_NAME
   BUDGET_TYPE_DESC
   BUDGET_AMT
   ACC_ID
   EXP_ID
   BUDGET_TYPE
   BUDGET_YEAR
   MAP_ACC_CODE
   EXP_COUNT
End Enum

Private Enum COL_JOURNAL
   C_ACC_ID = 0
   C_EF_TYPE
   C_JR_FLAG
   C_JR_DESC
   C_JR_AMT
   count
End Enum

Private Sub cboSenderName_Change()
On Error GoTo ErrHandle
   
  txtSenderPos.Text = cboSenderName.Text2
   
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
   
  txtSenderPos.Text = cboSenderName.Text2
   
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
   
   mMode = Add
   Call SetMode(Me, mMode)
   Call SetLocalMode
   ClearMainData
   ClearDetailData
   txtBudgetYear.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   If mMode = Add Then
      mMode = Initial
      Call ClearMainData
      Call ClearDetailData
      
   Else
      Call GetSendRequestBack

       mMode = Ready
   End If
   
   Call SetMode(Me, mMode)
   Call SetLocalMode
   If txtSendNo.Enabled Then
      txtSendNo.SetFocus
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdCancelSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ยืนยันยกเลิกการนำฝากเงินเบิกเกิน", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CancelSendRequestBack Then
      GoTo BEFORE_EXIT
   End If
   
   mStatus = "N"
   lblStatus.Caption = "สถานะ : " & "ยกเลิกนำฝากเบิกเกิน"
   mMode = Ready
   Call SetMode(Me, mMode)
   Call SetLocalMode
   If txtSendNo.Enabled Then
      txtSendNo.SetFocus
   End If

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSend_Click")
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
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus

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
   
'   If MsgBox("ยืนยันยกเลิกการนำฝากเงินเบิกเกิน", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
'      GoTo BEFORE_EXIT
'   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "การนำฝากเงินเบิกเกินเลขที่ " & txtSendNo.Text & " "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteSendRequestBack Then
      GoTo BEFORE_EXIT
   End If
   
   mStatus = ""
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode
   ClearMainData
   ClearDetailData
   If txtSendNo.Enabled Then
      txtSendNo.SetFocus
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
         frm2.P_DOC_TYPE = "A303"
         frm2.P_DOC_ID = mSendId
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A3"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   
   mMode = edit
   Call SetMode(Me, mMode)
   Call SetLocalMode

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then GoTo BEFORE_EXIT
   
   If Not CheckExpBudgetAmt() Then
      GoTo BEFORE_EXIT
   End If
   
   mCArrayExpense(grdExpense.Row, COL_EXPENSE.BUDGET_AMT) = txtBudgetAmt.Text
   grdExpense.Rebind
   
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

Private Function CheckExpBudgetAmt() As Boolean
On Error GoTo ErrHandle
   Dim i As Integer
   Dim totalBudgetAmt As Double
   Dim totalSendAmt As Double
   Dim diffAmt As Double
   CheckExpBudgetAmt = False
   For i = 1 To mCArrayExpense.ItemCount
      If i = grdExpense.Row Then
         totalBudgetAmt = totalBudgetAmt + CDbl(Unformat_Money(txtBudgetAmt.Text))
      Else
         totalBudgetAmt = totalBudgetAmt + CDbl(Unformat_Money(mCArrayExpense(i, COL_EXPENSE.BUDGET_AMT)))
      End If
   Next i
   
   totalSendAmt = CDbl(UnFormat_Number(txtSendAmt.Text))
   diffAmt = Round(totalBudgetAmt, 2) - totalSendAmt
   If diffAmt > 0 Then
      Call GetResMsg(0, "จำนวนเงินคืนเงินงบประมาณ มากกว่าเงินที่นำฝาก", , vbExclamation, MSG_TITLE_EXCLAMATION)
      Exit Function
   End If
   CheckExpBudgetAmt = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckExpBudgetAmt")
   Err.Raise gErrhandler.LastErrNo, "CheckExpBudgetAmt", gErrhandler.LastErrMsg
End Function

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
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

Private Sub cmdRequest_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS302s
   
   Set frm = New frmACCS302s
'   frm.P_REQ_TYPE = REQUEST_TYPE_2
   frm.P_STATUS = REQUEST_STATUS_Y
   frm.P_SRH_OPTION = "O"
   frm.Show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If

   ClearDetailData
   txtRequestNo.Text = frm.gREQ_NO
   mReqID = frm.gREQ_ID
   
   If Not GetForSendRequestBack Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If Not LstForJournal(FRM311_INSERT) Then GoTo BEFORE_EXIT
   If Not LookUpAccJR Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   Call GetSendRequestBack

   mMode = Ready
   
   Call SetMode(Me, mMode)
   Call SetLocalMode
   If txtSendNo.Enabled Then
      mLock.UnlockUI
      txtSendNo.SetFocus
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   Call LookupSearch

   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LookupSearch()
On Error GoTo ErrHandle
Dim frm As frmACCS311s

   Set frm = New frmACCS311s
   frm.Show vbModal
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   mSendId = frm.P_SEND_ID
   txtSendNo.Text = frm.P_SEND_NO

   If GetSendRequestBack() Then
      mMode = Ready
      Call SetMode(Me, mMode)
      Call SetLocalMode
      If txtSendNo.Enabled Then
         mLock.UnlockUI
         txtSendNo.SetFocus
      End If
   Else
      mMode = Initial
      Call SetMode(Me, mMode)
      Call SetLocalMode
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookupSearch")
   Err.Raise gErrhandler.LastErrNo, "LookupSearch", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSendNo_Click()
On Error GoTo ErrHandle

   Call LookupSearch

   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSendNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
     
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
   SmartTab1.DrawImage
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
   Call mLock.Init(Me)

   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdCancelSend.tag = "CANCEL"
   
   Call InitForm_Style(Me, True, True)
   Call InitialGrid
   Call InitialGridExpense
   Set mCArrayJournal = New CgrdArray
   
   mMode = Initial
   Call SetUI
   Call SetMode(Me, mMode)
   Call SetControlProperty
   Call SetLocalMode
      
   SmartTab1.AddMenu ("เช็คนำฝาก")
   SmartTab1.AddMenu ("เงินสดส่งคืน")
   SmartTab1.AddMenu ("รายการค่าใช้จ่าย")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   Me.tag = SCREEN_ID
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearMainData()
On Error GoTo ErrHandle
   
   txtSendNo.Text = ""
   txtBudgetYear.Text = ""
   mskDate.Text = gConstMskDate
   txtPayInNo.Text = ""
   txtDepositId.Text = ""
   cboSenderName.Text = ""
   txtSenderPos.Text = ""
   
   txtFundCode.Text = ""
   txtGF01BDNo.Text = ""
   txtGF01BENo.Text = ""
   txtGF12No.Text = ""
   txtGF16No.Text = ""
   txtSendAmt.Text = ""
   
   txtRequestNo.Text = ""
   txtRequestName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMainData")
   Err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailData()
On Error GoTo ErrHandle
   
   txtChequeNo.Text = ""
   txtChequeDate.Text = ""
   txtChequeAmt.Text = ""
   txtBank.Text = ""
   txtBranch.Text = ""
   txtPayee.Text = ""
   
   txtWageMonth.Text = ""
   txtWageYear.Text = ""
   txtReceiptTotalAmt.Text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If mCArrayReturn.ItemCount > 0 Then
      mCArrayReturn.Clear
      mCGridExReturn.Rebind
   End If
   
   If mCArrayExpense.ItemCount > 0 Then
      mCArrayExpense.Clear
      mCGridEXExpense.Rebind
   End If

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMainData")
   Err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Dim m_RtColCount As Long
   Dim m_RtGXColumns() As GXColumn
   Dim m_RtTotalWidth As Long

   '======= grin ใบเสร็จรับคืนเงินค่าจ้าง ==========================
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อลูกจ้าง/พนักงานราชการ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ตำแหน่ง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เงินเดือน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ส่งคืน", 3, jgexAlignRight)

   m_TotalWidth = 33

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(COL.STP_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   '======= grin ใบเสร็จรับคืนเงินอื่นๆ ==========================
   Set mCGridExReturn = New CGridEX
   Set mCArrayReturn = New CgrdArray

   Call Grid_Init_Default(grdReturn, True, True, True)

   Call AddGridColumn(m_RtGXColumns, m_RtColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_RtGXColumns, m_RtColCount, jgexText, jgexEditNone, "รหัสอ้างอิงใบเสร็จรับเงิน", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_RtGXColumns, m_RtColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงินคืน", 4, jgexAlignCenter)
   Call AddGridColumn(m_RtGXColumns, m_RtColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงินคืน", 4, jgexAlignLeft)
   Call AddGridColumn(m_RtGXColumns, m_RtColCount, jgexText, jgexEditNone, "รับเงินจาก", 5, jgexAlignLeft)
   Call AddGridColumn(m_RtGXColumns, m_RtColCount, jgexText, jgexEditNone, "รหัสชำระเงินด้วย", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_RtGXColumns, m_RtColCount, jgexText, jgexEditNone, "ชำระเงินด้วย", 3, jgexAlignCenter)
   Call AddGridColumn(m_RtGXColumns, m_RtColCount, jgexText, jgexEditNone, "จำนวนเงินที่รับคืน", 4, jgexAlignRight)
   
   m_RtTotalWidth = 19

   Call CrateGrid(grdReturn, m_RtGXColumns, m_RtTotalWidth)
   Call mCArrayReturn.Init(RT_COL.RT_COUNT)
   Call mCGridExReturn.InitObject(grdReturn, mCArrayReturn, , False)

   mCGridExReturn.AutoSortColumn = False
   mCGridExReturn.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub


Private Sub InitialGridExpense()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEXExpense = New CGridEX
   Set mCArrayExpense = New CgrdArray

   Call Grid_Init_Default(grdExpense, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงบประมาณ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคืน", 2, jgexAlignRight)

   m_TotalWidth = 13

   Call CrateGrid(grdExpense, m_GXColumns, m_TotalWidth)
   Call mCArrayExpense.Init(COL_EXPENSE.EXP_COUNT)
   Call mCGridEXExpense.InitObject(grdExpense, mCArrayExpense, , False)

   mCGridEXExpense.AutoSortColumn = False
   mCGridEXExpense.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub


Private Sub SetUI()
On Error GoTo ErrHandle
   Dim i As Integer
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   
   'Set mDataBookBank = New CgrdArray
   
   'Call LoadCboBookBank(cboBookBank, mDataBookBank, "B", , False, False)
   'Call InitCboBB
   Call InitialData
   
   cboSenderName.Clone = gCboOfficer
   cboSenderName.LockLevel = cbsOffice
   
   
   i = 0
   Call SetSmartTextBoxProperty(txtSendNo, i, , , 20)
   Call SetCtrlProperty(cmdSendNo, i)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, 4)
'   Call SetSmartTextBoxProperty(txtDocTypeName, i, True)
'   Call SetCtrlProperty(cmdDocType, i)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
''   Call SetSmartTextBoxProperty(txtPayInNo, i, , , 16)
   Call SetSmartTextBoxProperty(txtPayInNo, i, , eNumberOnly, 16)
   Call SetSmartTextBoxProperty(txtDepositId, i, , eNumberOnly, 5)

   Call SetCtrlProperty(cboSenderName, i)
   Call SetSmartTextBoxProperty(txtSenderPos, i, , , 100)
   Call SetSmartTextBoxProperty(txtFundCode, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtGF01BDNo, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtGF12No, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtGF16No, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtGF01BENo, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtRequestNo, i, , eNormal, 10)
   
   Call SetCtrlProperty(cmdRequest, i)
   
   txtSendAmt.tabIndex = i
   i = i + 1
'   Call SetSmartTextBoxProperty(txtSendAmt, i, True, eCurrency, 10)
   txtSendAmt.ForeColor = CONST_TEXT_BLUE

   'txtSendAmt.TabIndex = i: i = i + 1
   
   Call SetCtrlProperty(grdData, i)
   
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   
   If gUser.ORG_CENTER = "N" Then
      lblGF01BD.Caption = "เลขที่ GF10"
      lblGF12.Caption = "เลขที่ GF13"
      lblGF01BE.Visible = False
      txtGF01BENo.Visible = False
   Else
      lblGF01BD.Caption = "(BD) เลขที่ GF01"
      lblGF12.Caption = "เลขที่ GF12"
      lblGF01BE.Visible = True
      txtGF01BENo.Visible = True
   End If
   
'   Call initGrid
'   Call OnCmdDocTypeChange
   
'   Call SetIMode(Initial)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   cmdDetail.Visible = False
   cmdDetail.Enabled = False
   
   Select Case mMode
      ' INITIAL
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
                  obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
            If obj.name = "cmdSave" Or obj.name = "cmdCancel" Or obj.name = "cmdDelete" Then
               obj.Visible = False
            End If
         
            If TypeOf obj Is SmartTextBox Or TypeOf obj Is ComboSelect Then
               If obj.name <> "txtSendNo" Then
                  obj.Text = ""
               End If
            End If
         
         Next
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         cmdCancelSend.Visible = False
         cmdCancelSend.Enabled = False
         txtSendNo.Enabled = True
         cmdSendNo.Enabled = True
         mskDate.Text = gConstMskDate
         lblStatus.Caption = "สถานะ : "
         
      ' READY
      Case Ready
          For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
               obj.Visible = True
               obj.Enabled = cBoolTag(obj.tag)
            End If
            If obj.name = "cmdSave" Or obj.name = "cmdCancel" Then
               obj.Visible = False
            End If
            If obj.name = "cmdDelete" Then
               obj.Visible = True
               obj.Enabled = cBoolTag(obj.tag) 'And IIf(mStatus = "Y", True, False)
            End If
         Next
         
         If mStatus = "Y" Then
            cmdEdit.Visible = True
            cmdDelete.Visible = True
            cmdCancelSend.Visible = True
            If gUser.ORG_ID = mDocOrgID Then
                  cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
                  cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
                  cmdCancelSend.Enabled = cBoolTag(cmdCancelSend.tag)
            Else
                  cmdEdit.Enabled = False
                  cmdDelete.Enabled = False
                  cmdCancelSend.Enabled = False
            End If
            cmdDetail.Visible = True
            cmdDetail.Enabled = True
         Else
            cmdEdit.Visible = True
            cmdEdit.Enabled = False
            cmdDelete.Visible = True
            cmdDelete.Enabled = False
            cmdDetail.Visible = False
            cmdDetail.Enabled = False
            cmdCancelSend.Visible = False
            cmdCancelSend.Enabled = False
         End If
         
         SmartTab1.Enabled = True
         txtSendNo.Enabled = True
         cmdSendNo.Enabled = True
         If txtSendNo.Enabled Then
            mLock.UnlockUI
            txtSendNo.SetFocus
         End If
'         lblStatus.Caption = "สถานะ : "
        grdReturn.Enabled = True
        grdExpense.Enabled = True
      
      ' ADD
      Case Add
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         txtSendNo.Enabled = False
         cmdSendNo.Enabled = False
         txtBudgetYear.Enabled = True
         mskDate.Enabled = True
         cmdDate.Enabled = True
         txtPayInNo.Enabled = True
         txtDepositId.Enabled = True
         cboSenderName.Enabled = True
         txtSenderPos.Enabled = True
         cmdCancelSend.Visible = False
         cmdCancelSend.Enabled = False
         
         txtGF01BDNo.Enabled = True
         
         If gUser.ORG_CENTER = "Y" Then txtGF01BENo.Enabled = True
         
         txtGF12No.Enabled = True
         txtGF16No.Enabled = True
         
         txtRequestNo.Enabled = True
         cmdRequest.Enabled = True
         SmartTab1.Enabled = True
         grdData.Enabled = True
         grdExpense.Enabled = True
         txtBudgetAmt.Enabled = True
         cmdEditDetail.Enabled = True
         If txtBudgetYear.Enabled Then
            txtBudgetYear.SetFocus
         End If
         lblStatus.Caption = "สถานะ : "
      
      Case edit
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         txtSendNo.Enabled = False
         cmdSendNo.Enabled = False
         txtBudgetYear.Enabled = False
         mskDate.Enabled = True
         cmdDate.Enabled = True
         txtPayInNo.Enabled = True
         txtDepositId.Enabled = True
         cboSenderName.Enabled = True
         txtSenderPos.Enabled = True
         cmdCancelSend.Visible = False
         cmdCancelSend.Enabled = False
         txtGF01BDNo.Enabled = True
         
         If gUser.ORG_CENTER = "Y" Then txtGF01BENo.Enabled = True
         
         txtGF12No.Enabled = True
         txtGF16No.Enabled = True
         
         txtRequestNo.Enabled = False
         cmdRequest.Enabled = False
         SmartTab1.Enabled = True
         grdData.Enabled = True
         grdExpense.Enabled = True
         txtBudgetAmt.Enabled = False
         cmdEditDetail.Enabled = False
         If mskDate.Enabled Then
            mskDate.SetFocus
         End If
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function GetForSendRequestBack() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim cls As clsPipeData
   Dim clsExp As clsPipeData
   Dim clsReturn As clsPipeData
   Dim sData As String
   Dim Rowcount As Long
   Dim colCount As Long
   
   Dim rSendAmt As Double
   Dim sSendAmt As Double
   Dim sendAmt As Double
   Dim RcpAmt As Double

   GetForSendRequestBack = False
   
   strServiceName = "A3_GetForSendRequestBack"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", mReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_NO", txtRequestNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")
      
   tab2Show = ""
   
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then: GoTo BEFORE_EXIT
   sendAmt = 0
   RcpAmt = 0
   txtRequestNo.Text = GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "REQ_NO"))
   mReqID = GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "REQ_ID"))
   txtRequestName.Text = GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "REQ_NAME"))
   txtTotalDocAmt.Text = Format_Number(GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "TOTAL_DOC_AMT")))
   txtPaidAmt.Text = Format_Number(GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "TOTAL_PAY_AMT")))
   txtRemainAmt.Text = Format_Number(val(UnFormat_Number(txtTotalDocAmt.Text)) - val(UnFormat_Number(txtPaidAmt.Text)))
   mTotalReqAmt = val(GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "TOTAL_REQ_AMT")))
   mChequeID = GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "CHEQUE_ID"))
   
   If Len(mChequeID) > 0 Then
      txtChequeNo.Text = GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "CHEQUE_NO"))
      txtChequeDate.Text = ThaiDate(GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "CHEQUE_DATE")))
      txtBank.Text = GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "BANK_NAME"))
      txtBranch.Text = GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "BRANCH_NAME"))
      txtPayee.Text = GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "PAYEE"))
      txtChequeAmt.Text = Format_Number(GetDataSinglePipe(gSaSc.SASDGetValue(lngSout, "CHEQUE_AMT")))
      mChequeAmt = val(UnFormat_Number(txtChequeAmt.Text))
      sendAmt = val(UnFormat_Number(txtChequeAmt.Text))
   End If

   '======= ข้อมูลใบเสร็จรับคืนเงินค่าจ้าง
   sData = gSaSc.SASDGetValue(lngSout, "RCP_ROW_COUNT")
   Rowcount = val(sData)
   sData = gSaSc.SASDGetValue(lngSout, "RCP_COL_COUNT")
   colCount = val(sData)
   mCArray.Clear
   If Rowcount > 0 Then
      sSendAmt = 0
      RcpAmt = 0
      tab2Show = "S"
      Set cls = New clsPipeData
      If Not cls.Init(gSaSc, columnpipe, Rowcount, COL.STP_COUNT, lngSout) Then GoTo BEFORE_EXIT
      ReDim pData(COL.STP_COUNT) As String
      
      Call cls.SetValue(COL.STP_YEAR, "STP_YEAR")
      Call cls.SetValue(COL.STP_MONTH, "STP_MONTH")
      Call cls.SetValue(COL.RCP_NO, "RCP_NO")
      Call cls.SetValue(COL.EMP_NAME, "EMP_NAME")
      Call cls.SetValue(COL.EMP_POS, "EMP_POS")
      Call cls.SetValue(COL.SALARY_AMT, "SALARY_AMT")
      Call cls.SetValue(COL.RCP_AMT, "RCP_AMT")
      Call cls.SetValue(COL.RCP_ID, "RCP_ID")
      
      For i = 0 To Rowcount - 1
         pData(COL.SEQUENCE) = i + 1
         pData(COL.STP_YEAR) = cls.GetValue(COL.STP_YEAR)
         pData(COL.STP_MONTH) = LongMonthTH(val(cls.GetValue(COL.STP_MONTH)))
         pData(COL.RCP_NO) = cls.GetValue(COL.RCP_NO)
         pData(COL.EMP_NAME) = cls.GetValue(COL.EMP_NAME)
         pData(COL.EMP_POS) = cls.GetValue(COL.EMP_POS)
         pData(COL.SALARY_AMT) = Format_Number(cls.GetValue(COL.SALARY_AMT))
         pData(COL.RCP_AMT) = Format_Number(cls.GetValue(COL.RCP_AMT))
         pData(COL.RCP_ID) = cls.GetValue(COL.RCP_ID)
         RcpAmt = RcpAmt + val(UnFormat_Number(pData(COL.RCP_AMT)))
         mCArray.Add pData
         txtWageMonth.Text = pData(COL.STP_MONTH)
         txtWageYear.Text = pData(COL.STP_YEAR)
      Next i
      
      mCGridEX.Rebind
      sSendAmt = sendAmt + RcpAmt
      txtReceiptTotalAmt.Text = Format_Number(RcpAmt)
   End If
   '==============================================
   
   '======= ข้อมูลใบเสร็จรับคืนเงินอื่น ๆ
   Rowcount = 0
   colCount = 0
   sData = gSaSc.SASDGetValue(lngSout, "RETURN_ROW_CNT")
   Rowcount = val(sData)
   sData = gSaSc.SASDGetValue(lngSout, "RETURN_COL_CNT")
   colCount = val(sData)
   mCArrayReturn.Clear
   If Rowcount > 0 Then
      rSendAmt = 0
      RcpAmt = 0
      tab2Show = "R"
      Set clsReturn = New clsPipeData
      If Not clsReturn.Init(gSaSc, columnpipe, Rowcount, RT_COL.RT_COUNT, lngSout) Then GoTo BEFORE_EXIT
      ReDim pData(RT_COL.RT_COUNT) As String
      
      Call clsReturn.SetValue(RT_COL.RT_RCP_ID, "RETURN_RCP_ID")
      Call clsReturn.SetValue(RT_COL.RT_RCP_DATE, "RETURN_RCP_DATE")
      Call clsReturn.SetValue(RT_COL.RT_RCP_NO, "RETURN_RCP_NO")
      Call clsReturn.SetValue(RT_COL.DISPENSER_NAME, "DISPENSER_NAME")
      Call clsReturn.SetValue(RT_COL.RT_RCP_AMT, "RETURN_RCP_AMT")
      Call clsReturn.SetValue(RT_COL.PAY_TYPE, "PAY_TYPE")

      For i = 0 To Rowcount - 1
         pData(RT_COL.RT_SEQ) = i + 1
         pData(RT_COL.RT_RCP_ID) = clsReturn.GetValue(RT_COL.RT_RCP_ID)
         pData(RT_COL.RT_RCP_DATE) = ThaiDate(clsReturn.GetValue(RT_COL.RT_RCP_DATE))
         pData(RT_COL.RT_RCP_NO) = clsReturn.GetValue(RT_COL.RT_RCP_NO)
         pData(RT_COL.DISPENSER_NAME) = clsReturn.GetValue(RT_COL.DISPENSER_NAME)
         pData(RT_COL.RT_RCP_AMT) = Format_Number(clsReturn.GetValue(RT_COL.RT_RCP_AMT))
         RcpAmt = RcpAmt + val(UnFormat_Number(pData(RT_COL.RT_RCP_AMT)))
         pData(RT_COL.PAY_TYPE) = clsReturn.GetValue(RT_COL.PAY_TYPE)
         If pData(RT_COL.PAY_TYPE) = "CS" Then
            pData(RT_COL.PAY_TYPE_DESC) = "เงินสด"
         ElseIf pData(RT_COL.PAY_TYPE) = "CQ" Then
            pData(RT_COL.PAY_TYPE_DESC) = "เช็ค"
         ElseIf pData(RT_COL.PAY_TYPE) = "BO" Then
            pData(RT_COL.PAY_TYPE_DESC) = "โอนเงิน"
         End If
         mCArrayReturn.Add pData
      Next i
      
      mCGridExReturn.Rebind
      rSendAmt = sendAmt + RcpAmt
      txtReceiptTotalAmt.Text = Format_Number(RcpAmt)
   End If
   
   If tab2Show = "R" Then
      txtSendAmt.Text = Format_Number(rSendAmt)
   ElseIf tab2Show = "S" Then
      txtSendAmt.Text = Format_Number(sSendAmt)
   Else
      txtSendAmt.Text = Format_Number(sendAmt)
   End If
   
   '======= ข้อมูลรายละเอียดค่าใช้จ่าย tab 3
   Rowcount = 0
   colCount = 0
   sData = gSaSc.SASDGetValue(lngSout, "EXP_ROW_COUNT")
   Rowcount = val(sData)
   sData = gSaSc.SASDGetValue(lngSout, "EXP_COL_COUNT")
   colCount = val(sData)
  
   mCArrayExpense.Clear
   If Rowcount > 0 Then
      Set clsExp = New clsPipeData
      If Not clsExp.Init(gSaSc, columnpipe, Rowcount, COL_EXPENSE.EXP_COUNT, lngSout) Then GoTo BEFORE_EXIT
      ReDim pData(COL_EXPENSE.EXP_COUNT) As String
      
      Call clsExp.SetValue(COL_EXPENSE.acc_code, "ACC_CODE")
      Call clsExp.SetValue(COL_EXPENSE.ACC_NAME, "ACC_NAME")
      Call clsExp.SetValue(COL_EXPENSE.EXP_NAME, "EXP_NAME")
      Call clsExp.SetValue(COL_EXPENSE.BUDGET_TYPE, "BUDGET_TYPE")
      Call clsExp.SetValue(COL_EXPENSE.EXP_ID, "EXP_ID")
      Call clsExp.SetValue(COL_EXPENSE.BUDGET_YEAR, "BUDGET_YEAR")
      Call clsExp.SetValue(COL_EXPENSE.ACC_ID, "ACC_ID")
      Call clsExp.SetValue(COL_EXPENSE.BUDGET_AMT, "BUDGET_AMT")
      Call clsExp.SetValue(COL_EXPENSE.MAP_ACC_CODE, "MAP_ACC_CODE")
   
      For i = 0 To Rowcount - 1
         pData(COL_EXPENSE.SEQUENCE) = i + 1
         pData(COL_EXPENSE.acc_code) = clsExp.GetValue(COL_EXPENSE.acc_code)
         pData(COL_EXPENSE.ACC_NAME) = clsExp.GetValue(COL_EXPENSE.ACC_NAME)
         pData(COL_EXPENSE.EXP_NAME) = clsExp.GetValue(COL_EXPENSE.EXP_NAME)
         pData(COL_EXPENSE.BUDGET_TYPE) = clsExp.GetValue(COL_EXPENSE.BUDGET_TYPE)
         pData(COL_EXPENSE.EXP_ID) = clsExp.GetValue(COL_EXPENSE.EXP_ID)
         pData(COL_EXPENSE.BUDGET_YEAR) = clsExp.GetValue(COL_EXPENSE.BUDGET_YEAR)
         pData(COL_EXPENSE.ACC_ID) = clsExp.GetValue(COL_EXPENSE.ACC_ID)
         pData(COL_EXPENSE.BUDGET_AMT) = Format_Number(clsExp.GetValue(COL_EXPENSE.BUDGET_AMT))
         pData(COL_EXPENSE.MAP_ACC_CODE) = clsExp.GetValue(COL_EXPENSE.MAP_ACC_CODE)
         
         If pData(COL_EXPENSE.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
            pData(COL_EXPENSE.BUDGET_TYPE_DESC) = CONST_TEXT_BUDGET_TYPE_I
         ElseIf pData(COL_EXPENSE.BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
            pData(COL_EXPENSE.BUDGET_TYPE_DESC) = CONST_TEXT_BUDGET_TYPE_P
         ElseIf pData(COL_EXPENSE.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
            pData(COL_EXPENSE.BUDGET_TYPE_DESC) = CONST_TEXT_BUDGET_TYPE_O
         ElseIf pData(COL_EXPENSE.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
            pData(COL_EXPENSE.BUDGET_TYPE_DESC) = CONST_TEXT_BUDGET_TYPE_E
         End If
         mCArrayExpense.Add pData
      Next i
'      If mCArrayExpense.ItemCount = 1 And mTotalReqAmt <> val(txtChequeAmt.Text) Then
'         mCArrayExpense(1, COL_EXPENSE.BUDGET_AMT) = txtSendAmt.Text
'      End If
      mCGridEXExpense.Rebind
   End If
   
   GetForSendRequestBack = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetForSendRequestBack")
   Err.Raise gErrhandler.LastErrNo, "GetForSendRequestBack", gErrhandler.LastErrMsg
End Function

Private Function GetSendRequestBack() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim cls As clsPipeData
   Dim clsReturn As clsPipeData
   Dim clsExp As clsPipeData
   Dim sData As String
   Dim Rowcount As Long
   Dim colCount As Long
   Dim totalRcpAmt As Double


   GetSendRequestBack = False
   
   strServiceName = "A3_GetSendRequestBack"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SEND_ID", mSendId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SEND_NO", txtSendNo.Text) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")
      
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then: GoTo BEFORE_EXIT
      
   mSendId = gSaSc.SASDGetValue(lngSout, "SEND_ID")
   mChequeID = gSaSc.SASDGetValue(lngSout, "CHEQUE_ID")
   mDocOrgID = gSaSc.SASDGetValue(lngSout, "ORG_ID")
   txtSendNo.Text = gSaSc.SASDGetValue(lngSout, "SEND_NO")
   txtRequestNo.Text = gSaSc.SASDGetValue(lngSout, "REQ_NO")
   mReqID = gSaSc.SASDGetValue(lngSout, "REQ_ID")
   txtBudgetYear.Text = gSaSc.SASDGetValue(lngSout, "BUDGET_YEAR")
   mskDate.Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "PAY_IN_DATE"))
   txtPayInNo.Text = gSaSc.SASDGetValue(lngSout, "PAY_IN_NO")
   txtDepositId.Text = gSaSc.SASDGetValue(lngSout, "DEPOSIT_ID")
   txtGF01BDNo.Text = gSaSc.SASDGetValue(lngSout, "GF01BD_NO")
   txtGF12No.Text = gSaSc.SASDGetValue(lngSout, "GF12_NO")
   txtGF16No.Text = gSaSc.SASDGetValue(lngSout, "GF16_NO")
   txtGF01BENo.Text = gSaSc.SASDGetValue(lngSout, "GF01BE_NO")
   txtSendAmt.Text = Format_Number(gSaSc.SASDGetValue(lngSout, "SEND_AMT"))
   cboSenderName.Text = gSaSc.SASDGetValue(lngSout, "SENDER_NAME")
   txtSenderPos.Text = gSaSc.SASDGetValue(lngSout, "SENDER_POS")
   txtRequestName.Text = gSaSc.SASDGetValue(lngSout, "REQ_NAME")
   txtTotalDocAmt.Text = Format_Number(gSaSc.SASDGetValue(lngSout, "TOTAL_REQ_AMT"))
   txtPaidAmt.Text = Format_Number(gSaSc.SASDGetValue(lngSout, "TOTAL_PAY_AMT"))
   txtRemainAmt.Text = Format_Number(val(UnFormat_Number(txtTotalDocAmt.Text)) - val(UnFormat_Number(txtPaidAmt.Text)))
   txtChequeNo.Text = gSaSc.SASDGetValue(lngSout, "CHEQUE_NO")
   txtChequeDate.Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "CHEQUE_DATE"))
   txtBank.Text = gSaSc.SASDGetValue(lngSout, "BANK_NAME")
   txtBranch.Text = gSaSc.SASDGetValue(lngSout, "BRANCH_NAME")
   txtPayee.Text = gSaSc.SASDGetValue(lngSout, "PAYEE")
   txtChequeAmt.Text = Format_Number(gSaSc.SASDGetValue(lngSout, "CHEQUE_AMT"))
   txtFundCode.Text = gSaSc.SASDGetValue(lngSout, "FUND_CODE")
   mStatus = gSaSc.SASDGetValue(lngSout, "STATUS")
   lblStatus.Caption = "สถานะ : " & IIf(mStatus = "Y", "นำฝาก", "ยกเลิกนำฝาก")
   
   txtCreateUser.Text = gSaSc.SASDGetValue(lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "UPDATE_DATETIME"))
   
   '======= ข้อมูลใบเสร็จรับคืนเงินค่าจ้าง
   sData = gSaSc.SASDGetValue(lngSout, "RCP_ROW_COUNT")
   Rowcount = val(sData)
   sData = gSaSc.SASDGetValue(lngSout, "RCP_COL_COUNT")
   colCount = val(sData)
   mCArray.Clear
   If Rowcount > 0 Then
      Set cls = New clsPipeData
      If Not cls.Init(gSaSc, columnpipe, Rowcount, COL.STP_COUNT, lngSout) Then GoTo BEFORE_EXIT
      totalRcpAmt = 0
      ReDim pData(COL.STP_COUNT) As String
      Call cls.SetValue(COL.STP_YEAR, "STP_YEAR")
      Call cls.SetValue(COL.STP_MONTH, "STP_MONTH")
      Call cls.SetValue(COL.RCP_NO, "RCP_NO")
      Call cls.SetValue(COL.EMP_NAME, "EMP_NAME")
      Call cls.SetValue(COL.EMP_POS, "EMP_POS")
      Call cls.SetValue(COL.SALARY_AMT, "SALARY_AMT")
      Call cls.SetValue(COL.RCP_AMT, "RCP_AMT")
      Call cls.SetValue(COL.RCP_ID, "RCP_ID")
      
      For i = 0 To Rowcount - 1
         pData(COL.SEQUENCE) = i + 1
         pData(COL.STP_YEAR) = cls.GetValue(COL.STP_YEAR)
         pData(COL.STP_MONTH) = cls.GetValue(COL.STP_MONTH)
         pData(COL.RCP_NO) = cls.GetValue(COL.RCP_NO)
         pData(COL.EMP_NAME) = cls.GetValue(COL.EMP_NAME)
         pData(COL.EMP_POS) = cls.GetValue(COL.EMP_POS)
         pData(COL.SALARY_AMT) = Format_Number(cls.GetValue(COL.SALARY_AMT))
         pData(COL.RCP_AMT) = Format_Number(cls.GetValue(COL.RCP_AMT))
         totalRcpAmt = totalRcpAmt + val(UnFormat_Number(pData(COL.RCP_AMT)))
         pData(COL.RCP_ID) = cls.GetValue(COL.RCP_ID)
         mCArray.Add pData
      Next i
      
      txtWageMonth.Text = LongMonthTH(Int(pData(COL.STP_MONTH)))
      txtWageYear.Text = pData(COL.STP_YEAR)
      txtReceiptTotalAmt.Text = Format_Number(totalRcpAmt)
      
      mCGridEX.Rebind
   End If
   
    '======= ข้อมูลใบเสร็จรับคืนเงินอื่น ๆ
   Rowcount = 0
   colCount = 0
   sData = gSaSc.SASDGetValue(lngSout, "RETURN_ROW_CNT")
   Rowcount = val(sData)
   sData = gSaSc.SASDGetValue(lngSout, "RETURN_COL_CNT")
   colCount = val(sData)
   mCArrayReturn.Clear
   If Rowcount > 0 Then
      tab2Show = "R"
      totalRcpAmt = 0
      Set clsReturn = New clsPipeData
      If Not clsReturn.Init(gSaSc, columnpipe, Rowcount, RT_COL.RT_COUNT, lngSout) Then GoTo BEFORE_EXIT
      ReDim pData(RT_COL.RT_COUNT) As String
      
      Call clsReturn.SetValue(RT_COL.RT_RCP_ID, "RETURN_RCP_ID")
      Call clsReturn.SetValue(RT_COL.RT_RCP_DATE, "RETURN_RCP_DATE")
      Call clsReturn.SetValue(RT_COL.RT_RCP_NO, "RETURN_RCP_NO")
      Call clsReturn.SetValue(RT_COL.DISPENSER_NAME, "DISPENSER_NAME")
      Call clsReturn.SetValue(RT_COL.RT_RCP_AMT, "RETURN_RCP_AMT")
      Call clsReturn.SetValue(RT_COL.PAY_TYPE, "PAY_TYPE")

      For i = 0 To Rowcount - 1
         pData(RT_COL.RT_SEQ) = i + 1
         pData(RT_COL.RT_RCP_ID) = clsReturn.GetValue(RT_COL.RT_RCP_ID)
         pData(RT_COL.RT_RCP_DATE) = ThaiDate(clsReturn.GetValue(RT_COL.RT_RCP_DATE))
         pData(RT_COL.RT_RCP_NO) = clsReturn.GetValue(RT_COL.RT_RCP_NO)
         pData(RT_COL.DISPENSER_NAME) = clsReturn.GetValue(RT_COL.DISPENSER_NAME)
         pData(RT_COL.RT_RCP_AMT) = Format_Number(clsReturn.GetValue(RT_COL.RT_RCP_AMT))
         totalRcpAmt = totalRcpAmt + val(UnFormat_Number(pData(RT_COL.RT_RCP_AMT)))
         pData(RT_COL.PAY_TYPE) = clsReturn.GetValue(RT_COL.PAY_TYPE)
         If pData(RT_COL.PAY_TYPE) = "CS" Then
            pData(RT_COL.PAY_TYPE_DESC) = "เงินสด"
         ElseIf pData(RT_COL.PAY_TYPE) = "CQ" Then
            pData(RT_COL.PAY_TYPE_DESC) = "เช็ค"
         ElseIf pData(RT_COL.PAY_TYPE) = "BO" Then
            pData(RT_COL.PAY_TYPE_DESC) = "โอนเงิน"
         End If
         mCArrayReturn.Add pData
      Next i
      
      mCGridExReturn.Rebind
      txtReceiptTotalAmt.Text = Format_Number(totalRcpAmt)
   End If
      
   '======= ข้อมูลรายละเอียดค่าใช้จ่าย tab 3
   Rowcount = 0
   colCount = 0
   sData = gSaSc.SASDGetValue(lngSout, "EXP_ROW_COUNT")
   Rowcount = val(sData)
   sData = gSaSc.SASDGetValue(lngSout, "EXP_COL_COUNT")
   colCount = val(sData)
  
   mCArrayExpense.Clear
   If Rowcount > 0 Then
      Set clsExp = New clsPipeData
      
      If Not clsExp.Init(gSaSc, columnpipe, Rowcount, COL_EXPENSE.EXP_COUNT, lngSout) Then GoTo BEFORE_EXIT

      ReDim pData(COL_EXPENSE.EXP_COUNT) As String
      
      Call clsExp.SetValue(COL_EXPENSE.acc_code, "ACC_CODE")
      Call clsExp.SetValue(COL_EXPENSE.ACC_NAME, "ACC_NAME")
      Call clsExp.SetValue(COL_EXPENSE.EXP_NAME, "EXP_NAME")
      Call clsExp.SetValue(COL_EXPENSE.BUDGET_TYPE, "BUDGET_TYPE")
      Call clsExp.SetValue(COL_EXPENSE.EXP_ID, "EXP_ID")
      Call clsExp.SetValue(COL_EXPENSE.BUDGET_YEAR, "EXP_BUDGET_YEAR")
      Call clsExp.SetValue(COL_EXPENSE.BUDGET_AMT, "BUDGET_AMT")
      Call clsExp.SetValue(COL_EXPENSE.ACC_ID, "ACC_ID")
   
      For i = 0 To Rowcount - 1
         pData(COL_EXPENSE.SEQUENCE) = i + 1
         pData(COL_EXPENSE.acc_code) = clsExp.GetValue(COL_EXPENSE.acc_code)
         pData(COL_EXPENSE.ACC_NAME) = clsExp.GetValue(COL_EXPENSE.ACC_NAME)
         pData(COL_EXPENSE.EXP_NAME) = clsExp.GetValue(COL_EXPENSE.EXP_NAME)
         pData(COL_EXPENSE.BUDGET_TYPE) = clsExp.GetValue(COL_EXPENSE.BUDGET_TYPE)
         pData(COL_EXPENSE.EXP_ID) = clsExp.GetValue(COL_EXPENSE.EXP_ID)
         pData(COL_EXPENSE.BUDGET_YEAR) = clsExp.GetValue(COL_EXPENSE.BUDGET_YEAR)
         pData(COL_EXPENSE.BUDGET_AMT) = Format_Number(clsExp.GetValue(COL_EXPENSE.BUDGET_AMT))
         pData(COL_EXPENSE.ACC_ID) = clsExp.GetValue(COL_EXPENSE.ACC_ID)
         
         If pData(COL_EXPENSE.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then
            pData(COL_EXPENSE.BUDGET_TYPE_DESC) = CONST_TEXT_BUDGET_TYPE_I
         ElseIf pData(COL_EXPENSE.BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then
            pData(COL_EXPENSE.BUDGET_TYPE_DESC) = CONST_TEXT_BUDGET_TYPE_P
         ElseIf pData(COL_EXPENSE.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then
            pData(COL_EXPENSE.BUDGET_TYPE_DESC) = CONST_TEXT_BUDGET_TYPE_O
         ElseIf pData(COL_EXPENSE.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then
            pData(COL_EXPENSE.BUDGET_TYPE_DESC) = CONST_TEXT_BUDGET_TYPE_E
         End If

         
         mCArrayExpense.Add pData
      Next i
      mCGridEXExpense.Rebind
   End If
   
   GetSendRequestBack = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSendRequestBack")
   Err.Raise gErrhandler.LastErrNo, "GetSendRequestBack", gErrhandler.LastErrMsg
End Function

Private Function LstForJournal(ByVal pServiceOption As String) As Boolean
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim retCode As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim expCount  As Integer


   LstForJournal = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", pServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_NO", txtPayInNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE_TH", mskDate.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", mReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", mChequeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", UnFormat_Number(txtReceiptTotalAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_AMT", UnFormat_Number(txtSendAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_ID", mSendId) Then GoTo BEFORE_EXIT
   
   If mCArray.ItemCount > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
      For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArray(i, COL.RCP_ID), i - 1) Then GoTo BEFORE_EXIT
      Next i
   ElseIf mCArrayReturn.ItemCount > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_COUNT", mCArrayReturn.ItemCount) Then GoTo BEFORE_EXIT
      For i = 1 To mCArrayReturn.ItemCount
         If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArrayReturn(i, RT_COL.RT_RCP_ID), i - 1) Then GoTo BEFORE_EXIT
      Next i
   End If
   
   expCount = 0
   For i = 1 To mCArrayExpense.ItemCount
      If val(mCArrayExpense(i, COL_EXPENSE.BUDGET_AMT)) > 0 Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_AMT", UnFormat_Number(mCArrayExpense(i, COL_EXPENSE.BUDGET_AMT)), expCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID", mCArrayExpense(i, COL_EXPENSE.ACC_ID), expCount) Then GoTo BEFORE_EXIT
         expCount = expCount + 1
      End If
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "EXP_COUNT", expCount) Then GoTo BEFORE_EXIT
      
   If Not modUtil.CallService(gSaSc, "A3_LstSendRequestBackForJournal", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   jr_budget_year = SASDGetValue(gSaSc, rcode, "JR_BUDGET_YEAR")
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL_JOURNAL.count, rcode)
   Call cls.SetValue(COL_JOURNAL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL_JOURNAL.C_JR_FLAG, "JR_FLAG")
   Call cls.SetValue(COL_JOURNAL.C_JR_DESC, "JOURNAL_DESC")
   Call cls.SetValue(COL_JOURNAL.C_EF_TYPE, "EF_TYPE")
   Call cls.SetValue(COL_JOURNAL.C_JR_AMT, "JR_AMT")
   Call mCArrayJournal.Init(COL.STP_COUNT)
   mCArrayJournal.Clear
   For i = 0 To Rowcount - 1
      ReDim pData(COL.STP_COUNT) As String
      pData(COL_JOURNAL.C_ACC_ID) = cls.GetValue(COL_JOURNAL.C_ACC_ID)
      pData(COL_JOURNAL.C_JR_FLAG) = cls.GetValue(COL_JOURNAL.C_JR_FLAG)
      pData(COL_JOURNAL.C_JR_DESC) = cls.GetValue(COL_JOURNAL.C_JR_DESC)
      pData(COL_JOURNAL.C_EF_TYPE) = cls.GetValue(COL_JOURNAL.C_EF_TYPE)
      pData(COL_JOURNAL.C_JR_AMT) = cls.GetValue(COL_JOURNAL.C_JR_AMT)
      mCArrayJournal.Add pData
   Next i


   LstForJournal = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LstForJournal")
   Err.Raise gErrhandler.LastErrNo, "LstForJournal", gErrhandler.LastErrMsg

End Function

Private Function LookUpAccJR() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim efType As String
   
   LookUpAccJR = False
   Set mClsJr = New clsAccJournal
   Call mClsJr.Initialize
   

   For i = 1 To mCArrayJournal.ItemCount
      If efType <> mCArrayJournal(i, COL_JOURNAL.C_EF_TYPE) Then
         efType = mCArrayJournal(i, COL_JOURNAL.C_EF_TYPE)
         Call mClsJr.AddHeader(txtBudgetYear.Text, gUser.ORG_ID, DateDMY2YMD(mskDate.Text), mCArrayJournal(i, COL_JOURNAL.C_JR_DESC), mCArrayJournal(i, COL_JOURNAL.C_EF_TYPE))
      End If
      
      Call mClsJr.AddJrDetail(mCArrayJournal(i, COL_JOURNAL.C_JR_FLAG), mCArrayJournal(i, COL_JOURNAL.C_JR_AMT), mCArrayJournal(i, COL_JOURNAL.C_ACC_ID), "", "", "")
   Next i

   If Not mClsJr.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   LookUpAccJR = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJR")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJR", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sflag As String
Dim expCount As Integer
Dim lngRetCode As Long
Dim strRetMsg As String

   SaveData = False
'   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_BUDGET_YEAR", jr_budget_year) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_NO", Trim$(txtPayInNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPOSIT_ID", Trim$(txtDepositId.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF01BD_NO", txtGF01BDNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF12_NO", txtGF12No.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF16_NO", txtGF16No.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF01BE_NO", txtGF01BENo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_AMT", UnFormat_Number(txtSendAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SENDER_NAME", Trim$(cboSenderName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SENDER_POS", Trim$(txtSenderPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", mReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_FULLNAME", "") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   
   If mMode = edit Then

        If Not SASDAddVar(gSaSc, pSASD, "SEND_ID", mSendId) Then GoTo BEFORE_EXIT
        If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", Trim$(txtRequestNo.Text)) Then GoTo BEFORE_EXIT
        
   Else

        If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", mChequeID) Then GoTo BEFORE_EXIT
        
                If mCArray.ItemCount > 0 Then
           If Not SASDAddVar(gSaSc, pSASD, "RCP_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
           For i = 1 To mCArray.ItemCount
              If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArray(i, COL.RCP_ID), i - 1) Then GoTo BEFORE_EXIT
           Next i
        ElseIf mCArrayReturn.ItemCount > 0 Then
           If Not SASDAddVar(gSaSc, pSASD, "RCP_COUNT", mCArrayReturn.ItemCount) Then GoTo BEFORE_EXIT
           For i = 1 To mCArrayReturn.ItemCount
              If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArrayReturn(i, RT_COL.RT_RCP_ID), i - 1) Then GoTo BEFORE_EXIT
           Next i
        End If
        
        expCount = 0
        For i = 1 To mCArrayExpense.ItemCount
           If val(mCArrayExpense(i, COL_EXPENSE.BUDGET_AMT)) > 0 Then
              If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", mCArrayExpense(i, COL_EXPENSE.EXP_ID), expCount) Then GoTo BEFORE_EXIT
              If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", mCArrayExpense(i, COL_EXPENSE.BUDGET_YEAR), expCount) Then GoTo BEFORE_EXIT
              If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_AMT", UnFormat_Number(mCArrayExpense(i, COL_EXPENSE.BUDGET_AMT)), expCount) Then GoTo BEFORE_EXIT
              If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID", mCArrayExpense(i, COL_EXPENSE.ACC_ID), expCount) Then GoTo BEFORE_EXIT
              expCount = expCount + 1
           End If
        Next i
        If Not SASDAddVar(gSaSc, pSASD, "EXP_COUNT", expCount) Then GoTo BEFORE_EXIT

   End If
   
   If Not mClsJr.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   If mMode = edit Then
          If Not modUtil.CallService(gSaSc, "A3_UpdSendRequestBack", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
          If Not SASDShow_Return_Update(gSaSc, rcode, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   Else
         If Not modUtil.CallService(gSaSc, "A3_InsSendRequestBack", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
         If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
        
        mSendId = SASDGetValue(gSaSc, rcode, "SEND_ID")
        txtSendNo.Text = SASDGetValue(gSaSc, rcode, "SEND_NO")
   End If
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function CancelSendRequestBack() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sflag As String
Dim expCount As Integer

   CancelSendRequestBack = False
'   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_ID", mSendId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_FULLNAME", "") Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A3_CancelSendRequestBack", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   CancelSendRequestBack = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelSendRequestBack")
   Err.Raise gErrhandler.LastErrNo, "CancelSendRequestBack", gErrhandler.LastErrMsg
End Function

Private Function DeleteSendRequestBack() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sflag As String
Dim expCount As Integer

   DeleteSendRequestBack = False
'   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_ID", mSendId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_FULLNAME", "") Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A3_DelSendRequestBack", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DeleteSendRequestBack = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteSendRequestBack")
   Err.Raise gErrhandler.LastErrNo, "DeleteSendRequestBack", gErrhandler.LastErrMsg
End Function

Private Function ValidateReturnExpense() As Boolean
On Error GoTo ErrHandle
   Dim i As Integer
   Dim sumExpense As Double
   Dim sumSalary As Double
   
   ValidateReturnExpense = False
   sumExpense = 0
   For i = 1 To mCArrayExpense.ItemCount
      sumExpense = sumExpense + val(UnFormat_Number(mCArrayExpense(i, COL_EXPENSE.BUDGET_AMT)))
      If isSalaryAccountCode(mCArrayExpense(i, COL_EXPENSE.MAP_ACC_CODE)) Then
         sumSalary = sumSalary + val(UnFormat_Number(mCArrayExpense(i, COL_EXPENSE.BUDGET_AMT)))
      End If
   Next
   If val(UnFormat_Number(txtChequeAmt.Text)) > 0 And val(UnFormat_Number(txtChequeAmt.Text)) < mTotalReqAmt Then
      If sumExpense = 0 Then
         Call GetResMsg(0, "กรุณาระบุจำนวนเงินคืนรายการค่าใช้จ่าย", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
'   If sumExpense > val(UnFormat_Number(txtChequeAmt.Text)) And val(UnFormat_Number(txtReceiptTotalAmt.Text)) > 0 Then
'      If sumSalary > 0 And sumSalary <> val(UnFormat_Number(txtReceiptTotalAmt.Text)) Then
'         Call GetResMsg(0, "จำนวนเงินค่าใช้จ่ายที่เป็นค่าจ้าง ไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      End If
'   End If
   

    If Round(sumExpense, 2) <> val(UnFormat_Number(txtSendAmt.Text)) Then
       Call GetResMsg(0, "จำนวนเงินคืนรายการค่าใช้จ่ายทุกรายการรวมกันต้องเท่ากับจำนวนเงินที่นำฝาก", , vbExclamation, MSG_TITLE_EXCLAMATION)
       GoTo BEFORE_EXIT
    End If

      
   If val(UnFormat_Number(txtTotalDocAmt.Text)) < val(UnFormat_Number(txtSendAmt.Text)) Then
         Call GetResMsg(0, "จำนวนเงินค่าใช้จ่ายที่จะคืนให้งบประมาณ มากกว่าจำนวนเงินที่ขอเบิก (จำนวนเงินที่นำฝาก มากกว่าจำนวนเงินที่ขอเบิกตามฎีกา)", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
   End If
   
'   If val(UnFormat_Number(txtPaidAmt.Text)) > 0 And (val(UnFormat_Number(txtPaidAmt.Text)) < val(UnFormat_Number(txtSendAmt.Text))) Then
'         Call GetResMsg(0, "จำนวนเงินค่าใช้จ่ายที่จะคืนให้งบประมาณ มากกว่าจำนวนเงินที่จ่ายจริง (หากมีเช็คที่ต้องการจ่ายแต่ยังไม่จ่ายของฎีกาฉบับนี้ กรุณาทำการจ่ายให้ครบก่อน)", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'   ElseIf val(UnFormat_Number(txtPaidAmt.Text)) = 0 And (val(UnFormat_Number(txtTotalDocAmt.Text)) < val(UnFormat_Number(txtSendAmt.Text))) Then
'         Call GetResMsg(0, "จำนวนเงินค่าใช้จ่ายที่จะคืนให้งบประมาณ มากกว่าจำนวนเงินที่ขอเบิก", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'   End If
   
   ValidateReturnExpense = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
    Dim chkGfNo As String
    Dim stDate As String
    Dim payIndate As String
    '   If Not AccValidate_Lengh(txtSendNo.Text, lblDoc_NO.Caption, 1, 20, True, True) Then
'      mLock.UnlockUI
'      If txtSendNo.Enabled Then txtSendNo.SetFocus
'      GoTo BEFORE_EXIT
'   End If


   If Not AccValidate_Lengh(txtBudgetYear.Text, lblBudgetYear.Caption, 4, 4, True, True) Then
      mLock.UnlockUI
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
    stDate = "01/10/" & CInt(txtBudgetYear.Text) - 1
    payIndate = mskDate.Text
   If Not AccValidate_Date(mskDate.Text, lblPayInDate.Caption, True, True, True) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

    If DateCompare(payIndate, stDate) > 0 Then
        MsgBox GetMsg(Invalid_Data, lblPayInDate, " " & lblPayInDate & "ต้องไม่น้อยกว่าวันที่เริ่มต้นปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
        mLock.UnlockUI
        If mskDate.Enabled Then mskDate.SetFocus
        GoTo BEFORE_EXIT
    End If
         
   If Not AccValidate_Lengh(txtPayInNo.Text, lblPayIn_NO.Caption, 16, 16, True, True) Then
      mLock.UnlockUI
      If txtPayInNo.Enabled Then txtPayInNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtDepositId.Text, lblDepositId.Caption, 1, 10, True, True) Then
      mLock.UnlockUI
      If txtDepositId.Enabled Then txtDepositId.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(cboSenderName.Text, lblSenderName.Caption, 1, 100, True, True) Then
      mLock.UnlockUI
      If cboSenderName.Enabled Then cboSenderName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtSenderPos.Text, lblSenderPos.Caption, 1, 100, True, True) Then
      mLock.UnlockUI
      If txtSenderPos.Enabled Then txtSenderPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtGF01BDNo.Text, lblGF01BD.Caption, 10, 10, True, True) Then
      mLock.UnlockUI
      If txtGF01BDNo.Enabled Then txtGF01BDNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If gUser.ORG_CENTER = "Y" Then
        chkGfNo = "01"
  Else
        chkGfNo = "10"
  End If
   If Left$(txtGF01BDNo.Text, 2) <> chkGfNo Then
      Call GetResMsg(0, lblGF01BD & " ไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtGF01BDNo.Enabled Then txtGF01BDNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtGF12No.Text, lblGF12.Caption, 10, 10, True, True) Then
      mLock.UnlockUI
      If txtGF12No.Enabled Then txtGF12No.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If gUser.ORG_CENTER = "Y" Then
        chkGfNo = "12"
  Else
        chkGfNo = "13"
  End If
   If Left$(txtGF12No.Text, 2) <> chkGfNo Then
      Call GetResMsg(0, lblGF12 & " ไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtGF12No.Enabled Then txtGF12No.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtGF16No.Text, lblGF16.Caption, 10, 10, True, True) Then
      mLock.UnlockUI
      If txtGF16No.Enabled Then txtGF16No.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Left$(txtGF16No.Text, 2) <> "16" Then
      Call GetResMsg(0, "เลขที่ GF16 ไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtGF16No.Enabled Then txtGF16No.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If gUser.ORG_CENTER = "Y" Then
      If Not AccValidate_Lengh(txtGF01BENo.Text, lblGF01BE.Caption, 10, 10, False, True) Then
         mLock.UnlockUI
         If txtGF01BENo.Enabled Then txtGF01BENo.SetFocus
         GoTo BEFORE_EXIT
      End If
      If (Left$(txtGF01BENo.Text, 2) <> "01") And (Trim$(txtGF01BENo.Text) <> "") Then
         Call GetResMsg(0, "เลขที่ GF01(BE) ไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtGF01BENo.Enabled Then txtGF01BENo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(txtRequestNo.Text, Label8.Caption, 10, 10, True, True) Then
      mLock.UnlockUI
      If txtRequestNo.Enabled Then txtRequestNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Dim clsV As clsValidateCboOfficer
   Set clsV = New clsValidateCboOfficer
   Call clsV.AddCombo(cboSenderName)
   If Not clsV.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtSendAmt.Text, "จำนวนเงินนำฝาก", True, True) Then
      Call GetResMsg(0, "ไม่พบข้อมูลเงินนำฝากของฎีกาที่ระบุ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If mTotalReqAmt <> mChequeAmt Then
        If Not ValidateReturnExpense Then
           SmartTab1.Selected(2) = True
           mLock.UnlockUI
           If txtBudgetAmt.Enabled Then txtBudgetAmt.SetFocus
           GoTo BEFORE_EXIT
        End If
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub grdExpense_SelectionChange()
On Error GoTo ErrHandle
   
   Call FillExpenseDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdExpense_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillExpenseDetail()
   txtAccCode.Text = mCArrayExpense(grdExpense.Row, COL_EXPENSE.acc_code)
   txtAccName.Text = mCArrayExpense(grdExpense.Row, COL_EXPENSE.ACC_NAME)
   txtExpName.Text = mCArrayExpense(grdExpense.Row, COL_EXPENSE.EXP_NAME)
   txtBudgetType.Text = mCArrayExpense(grdExpense.Row, COL_EXPENSE.BUDGET_TYPE_DESC)
   txtBudgetAmt.Text = mCArrayExpense(grdExpense.Row, COL_EXPENSE.BUDGET_AMT)
End Sub

Private Sub SmartTab1_Click(Index As Integer)
   If Index = 0 Then
      fraRequestCheque.Visible = True
      fraReceipt.Visible = False
      fraExpense.Visible = False
      fraReturn.Visible = False
   ElseIf Index = 1 Then
      fraRequestCheque.Visible = False
      fraExpense.Visible = False
      If tab2Show = "R" Then
          fraReceipt.Visible = False
         fraReturn.Visible = True
      Else
         fraReceipt.Visible = True
         fraReturn.Visible = False
      End If
   ElseIf Index = 2 Then
      fraRequestCheque.Visible = False
      fraReceipt.Visible = False
      fraExpense.Visible = True
      fraReturn.Visible = False
   End If
End Sub

Private Sub txtRequestNo_Change()
On Error GoTo ErrHandle
   
   
   mReqID = ""
   txtSendAmt.Text = ""
   txtRequestName.Text = ""
   txtTotalDocAmt.Text = ""
   txtPaidAmt.Text = ""
   txtRemainAmt.Text = ""
   ClearDetailData
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRequestNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRequestNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtRequestNo.Text, Label8.Caption, 10, 10, True, True) Then
      mLock.UnlockUI
      If txtRequestNo.Enabled Then txtRequestNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call ClearDetailData

   
   If Not GetForSendRequestBack Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRequestNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSendNo_Change()
   If mMode = Ready Then
      mMode = Initial
      Call SetMode(Me, mMode)
      Call SetLocalMode
      Exit Sub
   End If
End Sub

Private Function isSalaryAccountCode(pMapAccCode As String) As Boolean
   isSalaryAccountCode = False
   If pMapAccCode = C_MAP_ACC_CODE_SALARAY Then
      isSalaryAccountCode = True
   End If
End Function


Private Sub txtSendNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSendNo.Text, lblDoc_NO.Caption, 1, 20, True, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mSendId = ""
   If GetSendRequestBack() Then
      mMode = Ready
      Call SetMode(Me, mMode)
      Call SetLocalMode
      If txtSendNo.Enabled Then
         mLock.UnlockUI
         txtSendNo.SetFocus
      End If
   Else
      mMode = Initial
      Call SetMode(Me, mMode)
      Call SetLocalMode
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSendNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
