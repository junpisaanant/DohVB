VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS507 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraDetail 
      BackColor       =   &H00E8EFE0&
      Height          =   2145
      Index           =   3
      Left            =   0
      TabIndex        =   84
      Top             =   3360
      Width           =   11505
      Begin VB.CommandButton cmdSaveSign 
         Caption         =   "บันทึก"
         Height          =   345
         Left            =   9030
         TabIndex        =   87
         Top             =   1710
         Width           =   1035
      End
      Begin VB.CommandButton cmdCancelSign 
         Caption         =   "ยกเลิก"
         Height          =   345
         Left            =   10110
         TabIndex        =   86
         Top             =   1710
         Width           =   1035
      End
      Begin VB.CommandButton cndEditSign 
         Caption         =   "แก้ไข"
         Height          =   345
         Left            =   735
         TabIndex        =   85
         Top             =   1710
         Width           =   1035
      End
      Begin EMS.ComboSelect cboOfficer 
         Height          =   315
         Index           =   0
         Left            =   1800
         TabIndex        =   90
         Top             =   360
         Width           =   3525
         _ExtentX        =   6218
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
      Begin EMS.SmartTextBox txtPosition 
         Height          =   315
         Index           =   0
         Left            =   1800
         TabIndex        =   91
         Top             =   735
         Width           =   3525
         _ExtentX        =   6218
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.ComboSelect cboOfficer 
         Height          =   315
         Index           =   1
         Left            =   7200
         TabIndex        =   94
         Top             =   360
         Width           =   3525
         _ExtentX        =   6218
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
      Begin EMS.SmartTextBox txtPosition 
         Height          =   315
         Index           =   1
         Left            =   7200
         TabIndex        =   95
         Top             =   735
         Width           =   3525
         _ExtentX        =   6218
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label lblSignName2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้ลงนาม (คนที่ 2)"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5700
         TabIndex        =   93
         Top             =   420
         Width           =   1365
      End
      Begin VB.Label lblSignPos2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6465
         TabIndex        =   92
         Top             =   795
         Width           =   600
      End
      Begin VB.Label lblSignPos1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1065
         TabIndex        =   89
         Top             =   795
         Width           =   600
      End
      Begin VB.Label lblSignName1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้ลงนาม (คนที่ 1)"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   315
         TabIndex        =   88
         Top             =   420
         Width           =   1350
      End
   End
   Begin VB.CommandButton cmdDelRpt 
      Caption         =   "ลบรายงาน"
      Height          =   375
      Left            =   60
      TabIndex        =   83
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   6330
      TabIndex        =   43
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdProgress 
      Caption         =   "ประมวลผล ผลรวมงบฯ"
      Height          =   375
      Left            =   4320
      TabIndex        =   42
      Top             =   6630
      Width           =   1965
   End
   Begin VB.CommandButton cmdOrder 
      Caption         =   "จัดลำดับ"
      Height          =   375
      Left            =   2910
      TabIndex        =   41
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำข้อมูล"
      Height          =   375
      Left            =   1500
      TabIndex        =   4
      Top             =   6630
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6640
      Left            =   0
      TabIndex        =   45
      Top             =   -60
      Width           =   11715
      Begin VB.Frame fraDetail 
         BackColor       =   &H00C0FFFF&
         Height          =   2145
         Index           =   2
         Left            =   -660
         TabIndex        =   68
         Top             =   750
         Width           =   11325
         Begin VB.CommandButton cmdSumReport 
            Caption         =   "..."
            Height          =   320
            Left            =   6915
            TabIndex        =   79
            Top             =   330
            Width           =   375
         End
         Begin VB.CommandButton cmdSumEdit 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   6840
            TabIndex        =   37
            Top             =   1620
            Width           =   1335
         End
         Begin VB.CommandButton cmdSumAdd 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   5490
            TabIndex        =   36
            Top             =   1620
            Width           =   1335
         End
         Begin VB.CommandButton cmdSumCancel 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   9795
            TabIndex        =   40
            Top             =   1620
            Width           =   1335
         End
         Begin VB.CommandButton cmdSumSave 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   8430
            TabIndex        =   39
            Top             =   1620
            Width           =   1335
         End
         Begin VB.CheckBox chkSumStatus 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   9360
            TabIndex        =   35
            Top             =   1260
            Value           =   1  'Checked
            Width           =   855
         End
         Begin VB.OptionButton optM 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ลบ"
            Height          =   315
            Left            =   7620
            TabIndex        =   34
            Top             =   1260
            Width           =   825
         End
         Begin VB.OptionButton optP 
            BackColor       =   &H00E8EFE0&
            Caption         =   "บวก"
            Height          =   315
            Left            =   6810
            TabIndex        =   33
            Top             =   1260
            Width           =   825
         End
         Begin VB.CommandButton cmdSumBudget 
            Caption         =   "..."
            Height          =   320
            Left            =   6915
            TabIndex        =   31
            Top             =   900
            Width           =   375
         End
         Begin GridEX20.GridEX grdData_SUM 
            Height          =   1875
            Left            =   120
            TabIndex        =   69
            Top             =   180
            Width           =   5235
            _ExtentX        =   9234
            _ExtentY        =   3307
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
            FormatStyle(1)  =   "frmACCS507.frx":0000
            FormatStyle(2)  =   "frmACCS507.frx":015C
            FormatStyle(3)  =   "frmACCS507.frx":020C
            FormatStyle(4)  =   "frmACCS507.frx":02C0
            FormatStyle(5)  =   "frmACCS507.frx":0398
            FormatStyle(6)  =   "frmACCS507.frx":0450
            FormatStyle(7)  =   "frmACCS507.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS507.frx":0550
         End
         Begin EMS.SmartTextBox txtSumBudgetName 
            Height          =   315
            Left            =   7320
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   900
            Width           =   3750
            _ExtentX        =   6615
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtSumBudgetCode 
            Height          =   315
            Left            =   5925
            TabIndex        =   30
            Top             =   900
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.CommandButton cmdSumDel 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   8190
            TabIndex        =   38
            Top             =   1620
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtSumReportName 
            Height          =   315
            Left            =   7320
            TabIndex        =   80
            TabStop         =   0   'False
            Top             =   330
            Width           =   3750
            _ExtentX        =   6615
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
         Begin EMS.SmartTextBox txtSumReportCode 
            Height          =   315
            Left            =   5925
            TabIndex        =   81
            Top             =   330
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   9999
            MaxLength       =   7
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
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิงจากรายงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5580
            TabIndex        =   82
            Top             =   135
            Width           =   1215
         End
         Begin VB.Label lblSumStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8775
            TabIndex        =   75
            Top             =   1260
            Width           =   465
         End
         Begin VB.Label lblSumTypeFlag 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5580
            TabIndex        =   74
            Top             =   1260
            Width           =   1095
         End
         Begin VB.Label lblSumBudget 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสรายการที่ต้องการนำมาทำการบวก / ลบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5580
            TabIndex        =   73
            Top             =   690
            Width           =   2955
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00C0E0FF&
         Height          =   2145
         Index           =   1
         Left            =   270
         TabIndex        =   66
         Top             =   2220
         Width           =   11445
         Begin VB.CommandButton cmdSaveFncDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   8520
            TabIndex        =   28
            Top             =   1530
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancelFncDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   9885
            TabIndex        =   29
            Top             =   1530
            Width           =   1335
         End
         Begin VB.CommandButton cmdDeleteFncDetail 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   6930
            TabIndex        =   26
            Top             =   1530
            Width           =   1335
         End
         Begin VB.CommandButton cmdAddFncDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   5580
            TabIndex        =   25
            Top             =   1530
            Width           =   1335
         End
         Begin VB.CommandButton cmdAccount 
            Caption         =   "..."
            Height          =   320
            Left            =   7410
            TabIndex        =   23
            Top             =   900
            Width           =   375
         End
         Begin GridEX20.GridEX grdData_D 
            Height          =   1845
            Left            =   90
            TabIndex        =   67
            Top             =   180
            Width           =   5355
            _ExtentX        =   9446
            _ExtentY        =   3254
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
            FormatStyle(1)  =   "frmACCS507.frx":0728
            FormatStyle(2)  =   "frmACCS507.frx":0884
            FormatStyle(3)  =   "frmACCS507.frx":0934
            FormatStyle(4)  =   "frmACCS507.frx":09E8
            FormatStyle(5)  =   "frmACCS507.frx":0AC0
            FormatStyle(6)  =   "frmACCS507.frx":0B78
            FormatStyle(7)  =   "frmACCS507.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmACCS507.frx":0C78
         End
         Begin EMS.SmartTextBox txtAccount_Name 
            Height          =   315
            Left            =   7800
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   900
            Width           =   3540
            _ExtentX        =   6244
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtAccount_Code 
            Height          =   315
            Left            =   6330
            TabIndex        =   22
            Top             =   900
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxValue        =   0
            MaxLength       =   20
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
         Begin VB.CommandButton cmdCopyFncDetail 
            Caption         =   "คัดลอกรายการ"
            Height          =   375
            Left            =   8280
            TabIndex        =   27
            Top             =   1530
            Width           =   1545
         End
         Begin EMS.SmartTextBox txtAccYear 
            Height          =   315
            Left            =   7080
            TabIndex        =   21
            Top             =   450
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
         Begin VB.Label lblAccYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผังบัญชีปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5595
            TabIndex        =   78
            Top             =   510
            Width           =   1395
         End
         Begin VB.Label lblAccountCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5610
            TabIndex        =   72
            Top             =   930
            Width           =   630
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00C0C0FF&
         Height          =   2145
         Index           =   0
         Left            =   570
         TabIndex        =   46
         Top             =   4260
         Width           =   11505
         Begin VB.CheckBox chkBold 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ตัวหนา"
            Height          =   255
            Left            =   9765
            TabIndex        =   14
            Top             =   570
            Value           =   1  'Checked
            Width           =   855
         End
         Begin VB.ComboBox cboUnderLine 
            Height          =   315
            Left            =   8445
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   540
            Width           =   1245
         End
         Begin VB.CommandButton cmdCopyDetail 
            Caption         =   "คัดลอกรายการ"
            Height          =   345
            Left            =   3390
            TabIndex        =   76
            Top             =   1710
            Width           =   1545
         End
         Begin VB.ComboBox cboFncTab 
            Height          =   315
            Left            =   8445
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   180
            Width           =   2175
         End
         Begin VB.ComboBox cboFncType 
            Height          =   315
            Left            =   1830
            TabIndex        =   10
            Text            =   "cboFncType"
            Top             =   930
            Width           =   2895
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่ม"
            Height          =   345
            Left            =   150
            TabIndex        =   5
            Top             =   1710
            Width           =   1035
         End
         Begin EMS.SmartTextBox txtFncBudgetName 
            Height          =   315
            Left            =   1830
            TabIndex        =   9
            Top             =   540
            Width           =   5565
            _ExtentX        =   9816
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtFncBudgetCode 
            Height          =   315
            Left            =   1830
            TabIndex        =   8
            Top             =   180
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   3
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
         Begin VB.CheckBox ChkStatus 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   9765
            TabIndex        =   16
            Top             =   930
            Value           =   1  'Checked
            Width           =   855
         End
         Begin VB.ComboBox cboCategory 
            Height          =   315
            Left            =   1830
            Style           =   2  'Dropdown List
            TabIndex        =   11
            Top             =   1320
            Width           =   2175
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไข"
            Height          =   345
            Left            =   1230
            TabIndex        =   6
            Top             =   1710
            Width           =   1035
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบ"
            Height          =   345
            Left            =   2310
            TabIndex        =   7
            Top             =   1710
            Width           =   1035
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิก"
            Height          =   345
            Left            =   10110
            TabIndex        =   19
            Top             =   1710
            Width           =   1035
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึก"
            Height          =   345
            Left            =   9030
            TabIndex        =   18
            Top             =   1710
            Width           =   1035
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   8460
            TabIndex        =   15
            Top             =   930
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
            MaxValue        =   99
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
         Begin EMS.SmartTextBox txtSummary 
            Height          =   315
            Left            =   8460
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1995
            _ExtentX        =   3519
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เส้นใต้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7905
            TabIndex        =   77
            Top             =   540
            Width           =   480
         End
         Begin VB.Label lblSummary 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผลรวมงบฯ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7635
            TabIndex        =   64
            Top             =   1320
            Width           =   750
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7710
            TabIndex        =   63
            Top             =   930
            Width           =   675
         End
         Begin VB.Label lblFncTab 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ระยะTab"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7755
            TabIndex        =   62
            Top             =   180
            Width           =   630
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   675
            TabIndex        =   61
            Top             =   930
            Width           =   1095
         End
         Begin VB.Label lblFncBudgetCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   390
            TabIndex        =   50
            Top             =   180
            Width           =   1380
         End
         Begin VB.Label lblFncBudgetName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อประเภทรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   49
            Top             =   555
            Width           =   1590
         End
         Begin VB.Label lblCategory 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมวดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1020
            TabIndex        =   48
            Top             =   1320
            Width           =   750
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   9210
            TabIndex        =   47
            Top             =   930
            Width           =   465
         End
      End
      Begin VB.CommandButton cmdShowData 
         Caption         =   "แสดงข้อมูล"
         Height          =   375
         Left            =   8940
         TabIndex        =   3
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdReport 
         Caption         =   "..."
         Height          =   320
         Left            =   4320
         TabIndex        =   2
         Top             =   240
         Width           =   375
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   51
         Top             =   6000
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9460
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   120
            Width           =   1900
            _ExtentX        =   3360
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
            TabIndex        =   57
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
            TabIndex        =   58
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
            TabIndex        =   59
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
            TabIndex        =   55
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8500
            TabIndex        =   54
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
            TabIndex        =   53
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   52
            Top             =   120
            Width           =   435
         End
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1260
         TabIndex        =   0
         Top             =   255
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
      Begin GridEX20.GridEX grdData 
         Height          =   2745
         Left            =   90
         TabIndex        =   65
         Top             =   720
         Width           =   11505
         _ExtentX        =   20294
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
         FormatStyle(1)  =   "frmACCS507.frx":0E50
         FormatStyle(2)  =   "frmACCS507.frx":0FAC
         FormatStyle(3)  =   "frmACCS507.frx":105C
         FormatStyle(4)  =   "frmACCS507.frx":1110
         FormatStyle(5)  =   "frmACCS507.frx":11E8
         FormatStyle(6)  =   "frmACCS507.frx":12A0
         FormatStyle(7)  =   "frmACCS507.frx":1380
         ImageCount      =   0
         PrinterProperties=   "frmACCS507.frx":13A0
      End
      Begin EMS_Control.SmartTab stbMenu 
         Height          =   450
         Left            =   90
         TabIndex        =   20
         Top             =   3510
         Width           =   11460
         _ExtentX        =   20214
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
      Begin EMS.SmartTextBox txtReportName 
         Height          =   315
         Left            =   4740
         TabIndex        =   70
         TabStop         =   0   'False
         Top             =   240
         Width           =   3825
         _ExtentX        =   6747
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
      Begin EMS.SmartTextBox txtReportCode 
         Height          =   315
         Left            =   3330
         TabIndex        =   1
         Top             =   240
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   9999
         MaxLength       =   7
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
      Begin VB.Label lblRepoerCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทรายงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2175
         TabIndex        =   71
         Top             =   255
         Width           =   1095
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   315
         TabIndex        =   60
         Top             =   255
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   44
      Top             =   6630
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS507"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS507"
Private Const SCREEN_ID = "ACCS507"
Private Const TITLE_NAME = "ข้อมูลประเภทรายการที่ใช้ในการแสดงงบ"

Private Const FNC_TYPE_M = "รายการหลัก"
Private Const FNC_TYPE_D = "รายการย่อย"
Private Const FNC_TYPE_S = "รายการผลรวมของรายการหลัก"

Private Const FNC_TAB_0 = "ไม่มีระยะ tab"
Private Const FNC_TAB_1 = "ระยะ tab 1"
Private Const FNC_TAB_2 = "ระยะ tab 2"
Private Const FNC_TAB_3 = "ระยะ tab 3"

Private Const UNDERLINE_N = "ไม่มีเส้นใต้"
Private Const UNDERLINE_S = "ขีดเส้นเดี่ยว"
Private Const UNDERLINE_D = "ขีดเส้นคู่"
Private oldSignName1 As String
Private oldSignPos1 As String
Private oldSignName2 As String
Private oldSignPos2 As String

Private mColl_D As Collection
Private mColl_SUM As Collection
Private Enum COL_REPORT
   REPORT_CODE = 0
   REPORT_NAME
   count
End Enum
Private Enum COL_D
   acc_code = 0
   acc_name
   FNC_BUDGET_D_ID
   FNC_BUDGET_ID
   ACC_ID
   CREATE_USER
   UPDATE_USER
   CREATE_DATETIME
   UPDATE_DATETIME
   ACC_BUDGET_YEAR
   count
End Enum

Private Enum COL_SUM
   FNC_BUDGET_CODE = 0
   FNC_BUDGET_NAME
   TYPE_FLAG_NAME
   
   FNC_BUDGET_ID
   REF_SUM_FB_ID
   Status
   DUP_FLAG
   SUM_ORDER
   TYPE_FLAG
   CREATE_USER
   UPDATE_USER
   CREATE_DATETIME
   UPDATE_DATETIME
   REF_REPORT_CODE
   REF_REPORT_NAME
   count
End Enum

Private Enum COL
   FNC_BUDGET_CODE = 0
   FNC_BUDGET_NAME
   FNC_TOT_SUM_BEFORE
   FNC_TOT_SUM_AFTER
   STATUS_NAME
   DUP_FLAG
   FNC_BUDGET_ID
   BUDGET_YEAR
   Status
   ACC_CATEGORY_ID
   ACC_CATEGORY_NAME
   CREATE_USER
   CREATE_DATETIME
   UPDATE_USER
   UPDATE_DATETIME
   REPORT_CODE
   REPORT_NAME
   ORDER_NO
   RPT_ORDER
   FNC_TAB
   REF_FNC_BUDGET_ID
   FNC_TYPE
   DETAIL_FLAG
   Remark
   UNDERLINE_FLAG
   BOLD_FLAG
   SUB_FLAG
   count
End Enum

Private mSCREEN_NO As String

Private imode_sum As Enum_ScrMode
Private iMode_fncD As Enum_ScrMode
Private iMode As Enum_ScrMode
Private imode_sign As Enum_ScrMode
Private CountAct As Long

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mGrid_D As CGridEX
Private mArray_D As CgrdArray

Private mGrid_SUM As CGridEX
Private mArray_SUM As CgrdArray

Private mclsArray As clsReport
Private mCboRent() As String
Private ORG_ID As String
Private ORG_CENTER As String
Private BUDGET_EQUIP_TYPE As String
Private mTRANS_ID As String


Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid_SUM()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mGrid_SUM = New CGridEX
Set mArray_SUM = New CgrdArray
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdData_SUM, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรายการ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรายการ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายการ", 4, jgexAlignCenter)

   m_TotalWidth = 15
   Call CrateGrid(grdData_SUM, m_GXColumns, m_TotalWidth, 300)
   
   Call mArray_SUM.Init(COL_SUM.count)
      
   Call mGrid_SUM.InitObject(grdData_SUM, mArray_SUM, , False)

   mGrid_SUM.AutoSortColumn = False
   mGrid_SUM.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid_SUM")
   Err.Raise gErrhandler.LastErrNo, "initGrid_SUM", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid_D()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mGrid_D = New CGridEX
Set mArray_D = New CgrdArray
Dim fmtCon As JSFmtCondition


   Call Grid_Init_Default(grdData_D, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี", 8, jgexAlignLeft)

   m_TotalWidth = 12
   Call CrateGrid(grdData_D, m_GXColumns, m_TotalWidth, 300)
   
   Call mArray_D.Init(COL_D.count)
      
   Call mGrid_D.InitObject(grdData_D, mArray_D, , False)

   grdData_D.Columns(1).Width = 1275
   grdData_D.Columns(2).Width = 3375


   mGrid_D.AutoSortColumn = False
   mGrid_D.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid_D")
   Err.Raise gErrhandler.LastErrNo, "initGrid_D", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรายการ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรายการ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลรวมงบฯก่อนปรับปรุง (บาท)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลรวมงบฯหลังปรับปรุง (บาท)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DUP_FLAG", 3, jgexAlignCenter, , , False)
   
   m_TotalWidth = 19
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
    grdData.Columns(COL.FNC_BUDGET_CODE + 1).Width = 1140
    grdData.Columns(COL.FNC_BUDGET_NAME + 1).Width = 4200
    grdData.Columns(COL.FNC_TOT_SUM_BEFORE + 1).Width = 2430
    grdData.Columns(COL.FNC_TOT_SUM_AFTER + 1).Width = 2430
    grdData.Columns(COL.STATUS_NAME + 1).Width = 810



   Set fmtCon = grdData.FmtConditions.Add(COL.DUP_FLAG + 1, jgexEqual, "Y")
   fmtCon.FormatStyle.ForeColor = &H800000
  ' fmtCon.FormatStyle.BackColor = &HEEEEEE

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboFncType_Click()
On Error GoTo ErrHandle

   If cboFncType.Text = FNC_TYPE_S Then
      lblCategory.ForeColor = CONST_TEXT_BLACK
   Else
      lblCategory.ForeColor = CONST_TEXT_BLUE
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboFncType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOfficer_Change(Index As Integer)
On Error GoTo ErrHandle

   txtPosition(Index).Text = cboOfficer(Index).Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOfficer_Click(Index As Integer)
On Error GoTo ErrHandle

   txtPosition(Index).Text = cboOfficer(Index).Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS522
   
   If Not AccValidate_Lengh(txtAccYear.Text, lblAccYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtAccYear.Visible And txtAccYear.Enabled Then
         txtAccYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   frm.BUDGET_YEAR = Trim$(txtAccYear.Text)
   frm.gSRH_FLAG = "Y"
   
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtAccount_Code.Text = frm.gAcc_code
      txtAccount_Name.Text = frm.gAcc_name
      txtAccount_Code.tag = frm.gAcc_id
   End If
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ClearFncSum()
On Error GoTo ErrHandle
   
   txtSumBudgetCode.Text = ""
   txtSumBudgetCode.tag = ""
   txtSumBudgetName.Text = ""
   optM.value = False
   optP.value = False
   chkSumStatus.value = vbUnchecked
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFncSum")
   Err.Raise gErrhandler.LastErrNo, "ClearFncSum", gErrhandler.LastErrMsg
End Function

Private Function ClearFncDetail()
On Error GoTo ErrHandle
   
   txtAccount_Code.Text = ""
   txtAccount_Name.Text = ""
   txtAccount_Code.tag = ""
   txtAccYear.Text = txtYear.Text
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFncDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearFncDetail", gErrhandler.LastErrMsg
End Function

Private Sub cmdAddFncDetail_Click()
On Error GoTo ErrHandle
   Dim row As Long
   Call ClearFncDetail
   Call LockAllControl(2)
   Call SetButtonFncDetail(Add)
   mLock.UnlockUI
   If txtAccYear.Visible And txtAccYear.Enabled Then
      txtAccYear.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddFncDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelFncDetail_Click()
On Error GoTo ErrHandle
   
   Call ClearFncDetail
   Call SetButton(Ready)
   Call EnableCondition
   Call FocusGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelFncDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelSign_Click()
On Error GoTo ErrHandle
   
   cboOfficer(0).Text = oldSignName1
   txtPosition(0).Text = oldSignPos1
   cboOfficer(1).Text = oldSignName2
   txtPosition(1).Text = oldSignPos2
   
   Call SetButtonSign(Ready)
   
   Call EnableCondition
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSign_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCopyDetail_Click()
On Error GoTo ErrHandle
   Dim pData() As String
   Dim frm As frmACCS507c
   Set frm = New frmACCS507c
   frm.SERVICE_OPTION = "1"
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   Call OncmdAddDetailClick
   
   pData = frm.CPY_DATA
   
   txtFncBudgetCode.Text = pData(COL_CPY.FNC_BUDGET_CODE)
   txtFncBudgetName.Text = pData(COL_CPY.FNC_BUDGET_NAME)
   cboFncType.Text = GetFncTypeName(pData(COL_CPY.FNC_TYPE))
   cboCategory.Text = GetCategoryName(pData(COL_CPY.ACC_CATEGORY_ID))
   cboFncTab.Text = GetFncTabName(pData(COL_CPY.FNC_TAB))
   cboUnderLine.Text = GetUnderLineName(pData(COL_CPY.UNDERLINE_FLAG))
   
   chkBold.value = IIf(pData(COL_CPY.BOLD_FLAG) = "Y", vbChecked, vbUnchecked)
   txtRemark.Text = pData(COL_CPY.Remark)
   
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCopyDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCopyFncDetail_Click()
On Error GoTo ErrHandle
   Dim pData() As String
   Dim frm As frmACCS507c
   Set frm = New frmACCS507c
   frm.SERVICE_OPTION = "2"
   Load frm
   frm.Show vbModal
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   pData = frm.CPY_DATA
    
   If Not CopyFB_D(frm.BUDGET_YEAR, pData(COL_CPY.FNC_BUDGET_ID)) Then GoTo BEFORE_EXIT
   
   Call GetData
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCopyFncDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteFncDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim sRow As String
   sRow = grdData.row
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายละเอียดรหัสบัญชีที่ใช้แสดงงบ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteFncDetail Then GoTo BEFORE_EXIT
   
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteFncDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnOrderClick(Optional serviceoption As String = "")
On Error GoTo ErrHandle

   Dim row As Long
   Dim frm As frmACCS508
   Set frm = New frmACCS508
   
   row = grdData.row
   
   If serviceoption = "" Then
      If mCArray(row, COL.FNC_TYPE) = "M" Then
         serviceoption = "1"
      ElseIf mCArray(row, COL.FNC_TYPE) = "S" Then
         serviceoption = "2"
      ElseIf mCArray(row, COL.FNC_TYPE) = "D" Then
         serviceoption = "2"
      Else
         serviceoption = "3"
      End If
   End If
   
   frm.FNC_BUDGET_DESCRIPTION = mCArray(row, COL.FNC_BUDGET_CODE) & " : " & mCArray(row, COL.FNC_BUDGET_NAME)
   frm.BUDGET_YEAR = txtYear.Text
   frm.REPORT_CODE = txtReportCode.Text
   frm.SERVICE_OPTION = serviceoption
   frm.FNC_BG_ID = mCArray(row, COL.FNC_BUDGET_ID)
   
   Load frm
   If Not frm.Load_Colplete Then GoTo BEFORE_EXIT
    frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   Call GetData
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOrderClick")
   Err.Raise gErrhandler.LastErrNo, "OnOrderClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelRpt_Click()
On Error GoTo ErrHandle

   If MsgBox(GetMsg(Delete_Data_Confirm, "ประเภทรายการหลัก (ที่ใช้ในการแสดงงบ)"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteReport Then GoTo BEFORE_EXIT
   
   If Not LoadData(, , False) Then
      Call SetButton(Accept)
      cmdAddDetail.Visible = True
      cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag)
   Else
      Call SetButton(Ready)
   End If
   
       
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelRpt_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdDelRpt_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrder_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
 
   Call OnOrderClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrder_Click")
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
   
   Dim clsRep As clsReport
   Dim mErrCode As Long
   Dim sumflag As String
   Dim frm As frmACCS507p
   
   Set frm = New frmACCS507p
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   sumflag = frm.sumflag
   
   Load frmPreview
'   Select Case txtReportCode.Text
   Select Case txtReportCode.tag
   
      'Case "ACCR520", "ACCR521", "ACCR522"
      Case "A"
         Set clsRep = New clsRptACCR520
         Set clsRep.VSPrinter = frmPreview.mSVSP
         
         Call clsRep.AddParam(txtReportName.Text, "TITLE_NAME")
         Call clsRep.AddParam(sumflag, "SUM_FLAG")
         Call clsRep.AddParam(txtReportCode.Text, "SCREEN_ID")
         Call clsRep.AddParam(txtYear.Text, "BUDGET_YEAR")
         Call clsRep.AddParam(txtReportCode.Text, "REPORT_CODE")
      'Case "ACCR523", "ACCR524", "ACCR525"
      Case "B"
'         If txtReportCode.Text <> "ACCR525" Then
'            Set clsRep = New clsRptACCR521
'         Else
'            Set clsRep = New clsRptACCR525
'         End If

         Set clsRep = New clsRptACCR521
         
         Set clsRep.VSPrinter = frmPreview.mSVSP
         
'         If txtReportCode.Text = "ACCR523" Then
'            Call clsRep.AddParam("รายงานแสดงฐานะการเงิน", "TITLE_NAME")
'         ElseIf txtReportCode.Text = "ACCR524" Then
'            Call clsRep.AddParam("รายงานแสดงผลการดำเนินงาน", "TITLE_NAME")
'         ElseIf txtReportCode.Text = "ACCR525" Then
'            Call clsRep.AddParam("รายงานรับ - จ่ายเงิน", "TITLE_NAME")
'         End If
         
         Call clsRep.AddParam(txtReportName.Text, "TITLE_NAME")
         Call clsRep.AddParam(sumflag, "SUM_FLAG")
         Call clsRep.AddParam(txtReportCode.Text, "SCREEN_ID")
         Call clsRep.AddParam(txtYear.Text, "BUDGET_YEAR")
         Call clsRep.AddParam(txtReportCode.Text, "REPORT_CODE")
      Case ""
      
   End Select

   If Not clsRep.Previews(mErrCode) Then GoTo BEFORE_EXIT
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

Private Sub cmdProgress_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim frm As frmACCS507p
   Set frm = New frmACCS507p
   Load frm
   frm.Show vbModal
   If frm.Cancel Then GoTo BEFORE_EXIT
   If Not A5_ProcessFBSum(frm.sumflag) Then GoTo BEFORE_EXIT
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdProgress_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim sPrintFormat As String

   Call OnCmdReportClick(txtReportCode, txtReportName, sPrintFormat)
   txtReportCode.tag = sPrintFormat
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not PrepareFB Then GoTo BEFORE_EXIT
   If Not LoadData() Then GoTo BEFORE_EXIT
   Call SetButton(Ready)
   Call FocusGrid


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

Private Sub OncmdAddDetailClick()
On Error GoTo ErrHandle

   Call ClearDetail
   Call SetButton(Add)
   Call LockAllControl(1)
   Call ChkFncType(mCArray(grdData.row, COL.FNC_TYPE))
   ChkStatus.value = vbChecked
   cboCategory.listindex = 0
   cboFncTab.listindex = 0
   cboUnderLine.listindex = 0
      
   mLock.UnlockUI
   txtFncBudgetCode.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OncmdAddDetailClick")
   Err.Raise gErrhandler.LastErrNo, "OncmdAddDetailClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   
   Call OncmdAddDetailClick

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   Dim row As Long
   row = grdData_D.row
   If mCArray.ItemCount > 0 Then
      Call SetButton(Ready)
   Else
      Call SetButton(Accept)
      cmdAddDetail.Visible = True
      cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag)
   End If
   Call EnableCondition
   Call FocusGrid
   grdData_D.row = row
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   
    
   Dim row As Long
   
   row = grdData.row
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ประเภทรายการหลัก (ที่ใช้ในการแสดงงบ)"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   If Not LoadData(, , False) Then
      Call SetButton(Accept)
      cmdAddDetail.Visible = True
      cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag)
   Else
      Call SetButton(Ready)
   End If
      
   grdData.row = row
   Call FocusGrid
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdDeleteDetail_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   
   Call SetButton(edit)
   Call LockAllControl(1)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initCombo()
On Error GoTo ErrHandle

   Call LoadComboCategory(cboCategory, True)
   
   Call ChkFncType("")
   
   Call cboFncTab.AddItem(FNC_TAB_0)
   Call cboFncTab.AddItem(FNC_TAB_1)
   Call cboFncTab.AddItem(FNC_TAB_2)
   Call cboFncTab.AddItem(FNC_TAB_3)
      
   Call cboUnderLine.AddItem(UNDERLINE_N)
   Call cboUnderLine.AddItem(UNDERLINE_S)
   Call cboUnderLine.AddItem(UNDERLINE_D)
   
   cboOfficer(0).Clone = gCboOfficer
   cboOfficer(0).LockLevel = cbsOffice
   cboOfficer(1).Clone = gCboOfficer
   cboOfficer(1).LockLevel = cbsOffice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCOmbo")
   Err.Raise gErrhandler.LastErrNo, "InitCOmbo", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetail()
On Error GoTo ErrHandle
   
   Dim ctrl As control
   
   For Each ctrl In Me
      
      If ctrl.name <> txtYear.name And ctrl.name <> txtReportCode.name And ctrl.name <> txtReportName.name And ctrl.name <> cboOfficer(0).name And ctrl.name <> txtPosition(0).name And ctrl.name <> cboOfficer(1).name And ctrl.name <> txtPosition(1).name Then
         Call ClearControlData(ctrl)
      End If
      
   Next ctrl
      
'   txtCreateDate.Text = ""
'   txtCreateUser.Text = ""
'   txtFncBudgetCode.Text = ""
'   txtFncBudgetName.Text = ""
'   txtUpdateDate.Text = ""
'   txtUpdateUser.Text = ""
'   txtRemark.Text = ""
'   txtSummary.Text = ""
'   cboCategory.listindex = -1
'   cboFncType.listindex = -1
'
'   cboFncTab.listindex = -1
'   ChkStatus.value = vbUnchecked
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim strChk As String
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   strChk = txtFncBudgetCode.Text
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
      
   End If

   Call GetData
      
   Call ChkFncType(mCArray(grdData.row, COL.FNC_TYPE))
   grdData.row = mCArray.FindPattern(COL.FNC_BUDGET_CODE, strChk)
   
   Call EnableCondition
   Call FocusGrid
   
'   If bAdd Then
'      Call ClearDetail
'      Call SetButton(Add)
'      ChkStatus.value = vbChecked
'      mLock.UnlockUI
'      txtFncBudgetCode.SetFocus
'   End If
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

Private Sub cmdSaveFncDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim strChk As String
   strChk = txtAccount_Code.Text
   If Not ValidateFncDetail Then GoTo BEFORE_EXIT
   If Not InsertDataFncDetail Then GoTo BEFORE_EXIT
   
   Call GetData(False)
   
   grdData_D.row = mArray_D.FindPattern(COL_D.acc_code, strChk)

   Call ClearFncDetail
   Call LockAllControl(2)
   Call SetButtonFncDetail(Add)
   mLock.UnlockUI
   
   If txtAccYear.Visible And txtAccYear.Enabled Then
      txtAccYear.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveFncDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveSign_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim bModeAdd As Boolean

   If Not ValidateFncSign Then GoTo BEFORE_EXIT
   If Not UpdFinancialSign Then GoTo BEFORE_EXIT
   
   If imode_sign = Add Then
      bModeAdd = True
   End If
   
   Call GetData
   Call EnableCondition
   Call FocusGrid

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveSign_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdShowData_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShowData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSumAdd_Click()
On Error GoTo ErrHandle
   Call ClearFncSum
   Call LockAllControl(3)
   Call SetButtonSum(Add)
   optP.value = True
   chkSumStatus.value = vbChecked
   txtSumReportCode.Text = txtReportCode.Text
   txtSumReportName.Text = txtReportName.Text
   mLock.UnlockUI
   txtSumBudgetCode.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSumAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSumBudget_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim frm As frmACCS507s
   Set frm = New frmACCS507s
   
   If Not AccValidate_Lengh(txtSumReportCode.Text, lblRepoerCode.Caption, 7, 7, True) Then
      mLock.UnlockUI: If txtSumReportCode.Enabled Then txtSumReportCode.SetFocus
      GoTo BEFORE_EXIT
   End If
    
   If txtSumReportName.Text = "" Then
      If Not LoadDataReport(txtSumReportCode, txtSumReportName) Then
         mLock.UnlockUI: If txtSumReportCode.Enabled Then txtSumReportCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   frm.BUDGET_YEAR = txtYear.Text
   frm.REP_CODE = txtSumReportCode.Text
   frm.pReportName = txtSumReportName.Text
   Load frm
   frm.Show vbModal
   If frm.Cancel Then GoTo BEFORE_EXIT
   txtSumReportCode.Text = frm.pReportCode
   txtSumReportName.Text = frm.pReportName
   txtSumBudgetCode.Text = frm.FNC_CODE
   txtSumBudgetCode.tag = frm.FNC_ID
   txtSumBudgetName.Text = frm.FNC_NAME
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSumBudget_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSumCancel_Click()
On Error GoTo ErrHandle
   Dim row As Long
   Dim str As String
   
   row = grdData_SUM.row
   Call ClearFncSum
   Call SetButtonSum(Ready)
   
   Call EnableCondition
   grdData_SUM.row = row
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSumCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSumDel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim sRow As String
   sRow = grdData.row
      
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายละเอียดผลรวมของรายการที่ใช้แสดงงบ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteFncSum Then GoTo BEFORE_EXIT
   
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSumDel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSumEdit_Click()
On Error GoTo ErrHandle

   Call LockAllControl(3)
   Call SetButtonSum(edit)
   mLock.UnlockUI
   txtSumBudgetCode.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSumEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdSumReport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call OnCmdReportClick(txtSumReportCode, txtSumReportName)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSumReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSumSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim bModeAdd As Boolean
   Dim strChk As String
   strChk = txtSumBudgetCode.Text
   If Not ValidateFncSum Then GoTo BEFORE_EXIT
   If Not InsertDataFncSum Then GoTo BEFORE_EXIT
   'Call EnableCondition
   If imode_sum = Add Then
      bModeAdd = True
   End If
   Call GetData
   grdData_SUM.row = mArray_SUM.FindPattern(COL_SUM.FNC_BUDGET_CODE, strChk)
   
   If bModeAdd Then
      Call ClearFncSum
      Call LockAllControl(3)
      Call SetButtonSum(Add)
      optP.value = True
      chkSumStatus.value = vbChecked
      mLock.UnlockUI
      txtSumBudgetCode.SetFocus
   Else
      Call FocusGrid
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSumSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cndEditSign_Click()
On Error GoTo ErrHandle

   Call LockAllControl(4)
   Call SetButtonSign(edit)
   mLock.UnlockUI
   cboOfficer(0).SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cndEditSign_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Set mArray_D = New CgrdArray
   Set mArray_SUM = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "PROCESS"
   cmdOrder.tag = "ORDER"
   cmdProgress.tag = "PROCESS"
   cmdPrint.tag = "PRINT"
   cmdShowData.tag = "SEARCH"
   cmdAddDetail.tag = "ADD_M"
   cmdEditDetail.tag = "EDIT_M"
   cmdDeleteDetail.tag = "DELETE_M"
   cmdAddFncDetail.tag = "ADD_D"
   cmdDeleteFncDetail.tag = "DELETE_D"
   cmdSumAdd.tag = "ADD_S"
   cmdSumEdit.tag = "EDIT_S"
   cmdSumDel.tag = "DELETE_S"
   cmdDelRpt.tag = "DELETE_R"
   cmdCopyFncDetail.tag = cmdAddFncDetail.tag
   cmdCopyDetail.tag = cmdAddDetail.tag
   cndEditSign.tag = "EDIT_SIGN"
   
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call initGrid_D
   Call initGrid_SUM
   Call ClearDetail
   Call SetButton(Accept)
   Call Set_TabMenu
   Call initCombo
   
   oldSignName1 = ""
   oldSignPos1 = ""
   oldSignName2 = ""
   oldSignPos2 = ""
   
   stbMenu.ShowMenu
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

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

Private Sub grdData_D_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   Call FocusGridFncDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_D_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   Call FocusGrid
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_SUM_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Call FocusGridFncSum
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SUM_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub stbMenu_Click(Index As Integer)
On Error GoTo ErrHandle
  Dim i As Long
  
   For i = 0 To fraDetail.count - 1
      fraDetail(i).Visible = False
   Next i
   
   fraDetail(Index).Visible = True
   
   If cboFncType.Text = FNC_TYPE_M Or cboFncType.Text = FNC_TYPE_D Then
      Call EnableControlFncDetail(True And iMode_fncD = Add)
   ElseIf cboFncType.Text = FNC_TYPE_S Then
      Call EnableControlFncDetail(False)
   Else
      Call EnableControlFncDetail(False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtAccount_Code_Change()
On Error GoTo ErrHandle
      txtAccount_Name.Text = ""
      txtAccount_Code.tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccount_Code_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call GetAccount
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccount_Code_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtAccYear_Change()
On Error GoTo ErrHandle

   If Len(txtAccYear.Text) <> 4 Then
      txtAccount_Code.Text = ""
      txtAccount_Code.Locked = True
      cmdAccount.Enabled = False
   Else
      txtAccount_Code.Locked = False
      cmdAccount.Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAccYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFncBudgetCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtFncBudgetCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFncBudgetCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReportCode_Change()
On Error GoTo ErrHandle
   
   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT

   Call ClearDetail
   Call ClearGrid
   Call SetButton(Accept)
   txtReportName.Text = ""
   txtReportCode.tag = ""
   oldSignName1 = ""
   oldSignPos1 = ""
   oldSignName2 = ""
   oldSignPos2 = ""
   cboOfficer(0).Text = ""
   txtPosition(0).Text = ""
   cboOfficer(1).Text = ""
   txtPosition(1).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReportCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReportCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(txtReportCode.Text) <> 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRepoerCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReportCode.Enabled Then txtReportName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Dim sPrintFormat As String
   
   Call LoadDataReport(txtReportCode, txtReportName, sPrintFormat)
   txtReportCode.tag = sPrintFormat
   
   mLock.UnlockUI
   txtReportCode.SetFocus
   
BEFORE_EXIT:
   mLock.UnlockUI
   txtReportCode.SetFocus
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReportCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtSumBudgetCode_Change()
On Error GoTo ErrHandle
   
   txtSumBudgetName.Text = ""
   txtSumBudgetCode.tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSumBudgetCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSumBudgetCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If txtSumBudgetCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSumBudget.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(2)
      If txtSumBudgetCode.Enabled Then txtSumBudgetCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtSumBudgetCode.Text) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblSumBudget.Caption, " [ต้องเท่ากับ 3 ตัวอักษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(2)
      If txtSumBudgetCode.Enabled Then txtSumBudgetCode.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   Call LoadDataSum
   
   mLock.UnlockUI
   txtSumBudgetCode.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSumBudgetCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSumReportCode_Change()
On Error GoTo ErrHandle
   
   txtSumReportName.Text = ""
   txtSumBudgetCode.Text = ""
   txtSumBudgetCode.tag = ""
   txtSumBudgetName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSumReportCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtSumReportCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(txtSumReportCode.Text) <> 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRepoerCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtSumReportCode.Enabled Then txtSumReportCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call LoadDataReport(txtSumReportCode, txtSumReportName)
   mLock.UnlockUI
   txtSumReportCode.SetFocus
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSumReportCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   
   Call ClearDetail
   Call ClearGrid
   Call SetButton(Accept)
   
   oldSignName1 = ""
   oldSignPos1 = ""
   oldSignName2 = ""
   oldSignPos2 = ""
   cboOfficer(0).Text = ""
   txtPosition(0).Text = ""
   cboOfficer(1).Text = ""
   txtPosition(1).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
      
   If mCArray.ItemCount < 1 Then GoTo BEFORE_EXIT
   Set mColl_D = New Collection
   Set mColl_SUM = New Collection
   mCArray.Clear
   mCGridEX.Rebind
   
   mArray_D.Clear
   mGrid_D.Rebind
   
   mArray_SUM.Clear
   mGrid_SUM.Rebind
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub txtYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If iMode <> Accept Then GoTo BEFORE_EXIT

   'Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function Validate_GetData() As Boolean
On Error GoTo ErrHandle
   Validate_GetData = False
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtReportCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRepoerCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReportCode.Enabled Then txtReportCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Len(txtReportCode.Text) <> 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRepoerCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReportCode.Enabled Then txtReportCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Dim sPrintFormat As String
   
   If txtReportName.Text = "" Then
      If Not LoadDataReport(txtReportCode, txtReportName, sPrintFormat) Then
         mLock.UnlockUI: If txtReportName.Enabled Then txtReportName.SetFocus
         GoTo BEFORE_EXIT
      End If
      txtReportCode.tag = sPrintFormat
   End If
   Validate_GetData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_GetData")
   Err.Raise gErrhandler.LastErrNo, "Validate_GetData", gErrhandler.LastErrMsg
End Function

Private Function GetData(Optional bSetMode As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim retCode As Long
Dim msg As String
Dim row As Long

   If Not Validate_GetData Then GoTo BEFORE_EXIT
   row = grdData.row
   If Not LoadData(retCode, msg) Then
      If retCode = RET_DATA_NOT_FOUND And Right$(msg, 11) = "BUDGET_YEAR" Then
         msg = "ปีงบประมาณ " & txtYear.Text & " ยังไม่มีการจัดทำข้อมูลประเภทรายการที่ใช้ในการแสดงงบ ต้องการจัดทำข้อมูลหรือไม่"
         If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         cmdAdd.Visible = True
         GoTo BEFORE_EXIT
      ElseIf retCode = RET_DATA_NOT_FOUND Then
         Call SetButton(Accept)
         
         cmdAddDetail.Visible = True
         cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag)
         
         cmdAdd.Visible = False
      End If
      GoTo BEFORE_EXIT
   End If
   If row < 1 Then row = 1
   If bSetMode Then
      Call SetButton(Ready)
   End If
   grdData.row = row
   
  
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function GetUnderLineName(sData As String) As String
On Error GoTo ErrHandle

   Select Case sData
      Case "D": GetUnderLineName = UNDERLINE_D
      Case "N": GetUnderLineName = UNDERLINE_N
      Case "S": GetUnderLineName = UNDERLINE_S
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUnderLineName")
   Err.Raise gErrhandler.LastErrNo, "GetUnderLineName", gErrhandler.LastErrMsg
End Function
Private Function GetFncTabName(sData As String) As String
On Error GoTo ErrHandle

   Select Case sData
      Case "0": GetFncTabName = FNC_TAB_0
      Case "1": GetFncTabName = FNC_TAB_1
      Case "2": GetFncTabName = FNC_TAB_2
      Case "3": GetFncTabName = FNC_TAB_3
      Case Else: GetFncTabName = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFncTabName")
   Err.Raise gErrhandler.LastErrNo, "GetFncTabName", gErrhandler.LastErrMsg
End Function
Private Function GetFncTypeName(sData As String) As String
On Error GoTo ErrHandle

   
   Select Case sData
      Case "M": GetFncTypeName = FNC_TYPE_M
      Case "D": GetFncTypeName = FNC_TYPE_D
      Case "S": GetFncTypeName = FNC_TYPE_S
      Case Else: GetFncTypeName = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFncTypeName")
   Err.Raise gErrhandler.LastErrNo, "GetFncTypeName", gErrhandler.LastErrMsg
End Function

Private Sub FocusGridFncSum()
On Error GoTo ErrHandle
   
   Dim row As Long
   
   If Not grdData_SUM.Enabled Then GoTo BEFORE_EXIT
   If grdData_SUM.ItemCount <= 0 Or grdData_SUM.row < 1 Then
      cmdSumEdit.Visible = False
      cmdSumDel.Visible = False
      GoTo BEFORE_EXIT
   End If
   row = grdData_SUM.row
   txtSumReportCode.Text = mArray_SUM(row, COL_SUM.REF_REPORT_CODE)
   txtSumReportName.Text = mArray_SUM(row, COL_SUM.REF_REPORT_NAME)
   txtSumBudgetCode.Text = mArray_SUM(row, COL_SUM.FNC_BUDGET_CODE)
   txtSumBudgetName.Text = mArray_SUM(row, COL_SUM.FNC_BUDGET_NAME)
   txtSumBudgetCode.tag = mArray_SUM(row, COL_SUM.REF_SUM_FB_ID)
   If mArray_SUM(row, COL_SUM.TYPE_FLAG) = "A" Then
      optP.value = True
      optM.value = False
   Else
      optP.value = False
      optM.value = True
   End If
   If mArray_SUM(row, COL_SUM.Status) = "Y" Then
      chkSumStatus.value = vbChecked
   Else
      chkSumStatus.value = vbUnchecked
   End If
'
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGridFncSum")
   Err.Raise gErrhandler.LastErrNo, "FocusGridFncSum", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGridFncDetail()
On Error GoTo ErrHandle
   
   If Not grdData_D.Enabled Then GoTo BEFORE_EXIT
   
   If mArray_D.ItemCount <= 0 Or grdData_D.row < 1 Then
      
      GoTo BEFORE_EXIT
   End If
   
   txtAccount_Code.Text = mArray_D(grdData_D.row, COL_D.acc_code)
   txtAccount_Code.tag = mArray_D(grdData_D.row, COL_D.ACC_ID)
   txtAccount_Name.Text = mArray_D(grdData_D.row, COL_D.acc_name)
   txtAccYear.Text = mArray_D(grdData_D.row, COL_D.ACC_BUDGET_YEAR)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGridFncDetail")
   Err.Raise gErrhandler.LastErrNo, "FocusGridFncDetail", gErrhandler.LastErrMsg
End Sub

Private Function FocusGrid()
On Error GoTo ErrHandle
Dim row As Long
   
   
   row = grdData.row
   Call ClearDetail
   If row < 1 Or mCArray.ItemCount < 1 Then
      Call SetButtonFncDetail(Accept)
      GoTo BEFORE_EXIT
   End If
   
   txtFncBudgetCode.Text = mCArray(row, COL.FNC_BUDGET_CODE)
   txtFncBudgetName.Text = Trim$(mCArray(row, COL.FNC_BUDGET_NAME))
   
   If mCArray(row, COL.Status) = "Y" Then
      ChkStatus.value = vbChecked
   Else
      ChkStatus.value = vbUnchecked
   End If
   
   If mCArray(row, COL.BOLD_FLAG) = "Y" Then
      chkBold.value = vbChecked
   Else
      chkBold.value = vbUnchecked
   End If
   
   
   If mCArray(row, COL.FNC_TYPE) <> "" Then
      cboFncType.Text = GetFncTypeName(mCArray(row, COL.FNC_TYPE))
   Else
      cboFncType.listindex = -1
      cboFncType.Text = ""
   End If
   
   If cboFncType.Text = FNC_TYPE_S Then
      lblCategory.ForeColor = CONST_TEXT_BLACK
   Else
      lblCategory.ForeColor = CONST_TEXT_BLUE
   End If
   
   If mCArray(row, COL.FNC_TAB) <> "" Then
      cboFncTab.Text = GetFncTabName(mCArray(row, COL.FNC_TAB))
   Else
      cboFncTab.listindex = -1
   End If
   If mCArray(row, COL.ACC_CATEGORY_NAME) <> "" Then
      cboCategory.Text = mCArray(row, COL.ACC_CATEGORY_NAME)
   Else
      cboCategory.listindex = -1
   End If
   
   If mCArray(row, COL.UNDERLINE_FLAG) <> "" Then
      cboUnderLine.Text = GetUnderLineName(mCArray(row, COL.UNDERLINE_FLAG))
   Else
      cboUnderLine.listindex = -1
   End If
   
   
   txtRemark.Text = mCArray(row, COL.Remark)
   txtSummary.Text = mCArray(row, COL.FNC_TOT_SUM_BEFORE)
   txtCreateUser.Text = mCArray(row, COL.CREATE_USER)
   txtCreateDate.Text = mCArray(row, COL.CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(row, COL.UPDATE_USER)
   txtUpdateDate.Text = mCArray(row, COL.UPDATE_DATETIME)
   
   Call CloneMarray(mColl_D.Item(row), mArray_D)
   mGrid_D.Rebind
   
   If mArray_D.ItemCount > 0 Then
      Call SetButtonFncDetail(Ready)
      Call FocusGridFncDetail
      
   Else
      Call SetButtonFncDetail(Initial)
   End If
   
   Call CloneMarray(mColl_SUM.Item(row), mArray_SUM)
   mGrid_SUM.Rebind
   If mArray_SUM.ItemCount > 0 Then
      Call SetButtonSum(Ready)
      Call FocusGridFncSum
   Else
      Call SetButtonSum(Initial)
   End If
   

   Call ChkFncType_M_D(mCArray(row, COL.FNC_TYPE))
        
         
         
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Function

Private Function LoadData(Optional retCode As Long, Optional retMsg As String, Optional bShowDataNotFound As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim RowcountD As Long
Dim pData() As String
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim tmpArray As CgrdArray
LoadData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", Trim$(txtReportCode.Text)) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSaSc, "A5_LstFinancialBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   retCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   retMsg = gSaSc.SASDGetValue(rcode, "CHK_MSG")
   If retCode = RET_DATA_NOT_FOUND And retMsg = "" Then
      If Not SASDShow_Return_Get(gSaSc, rcode, , , bShowDataNotFound) Then GoTo BEFORE_EXIT

   Else
      If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   End If
   
   'ข้อมูลผู้ลงนาม ในรายงานแสดงงบ
   oldSignName1 = SASDGetValue(gSaSc, rcode, "SIGN_NAME1")
   oldSignPos1 = SASDGetValue(gSaSc, rcode, "SIGN_POS1")
   oldSignName2 = SASDGetValue(gSaSc, rcode, "SIGN_NAME2")
   oldSignPos2 = SASDGetValue(gSaSc, rcode, "SIGN_POS2")
      
   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   
   If Not cls.Init(gSaSc, RowPipe, Rowcount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   Set tmpArray = New CgrdArray
   Set mColl_D = New Collection
   Set mColl_SUM = New Collection

   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      Call cls.SetValue(i, "RECORD")
      
      pData(COL.FNC_BUDGET_ID) = cls.GetValue(i)
      pData(COL.BUDGET_YEAR) = cls.GetValue(i)
      pData(COL.REPORT_CODE) = cls.GetValue(i)
      pData(COL.REPORT_NAME) = cls.GetValue(i)
      pData(COL.FNC_BUDGET_CODE) = cls.GetValue(i)
      pData(COL.FNC_BUDGET_NAME) = cls.GetValue(i)
      pData(COL.ACC_CATEGORY_ID) = cls.GetValue(i)
      pData(COL.Status) = cls.GetValue(i)
      pData(COL.ORDER_NO) = cls.GetValue(i)
      pData(COL.RPT_ORDER) = cls.GetValue(i)
      pData(COL.DUP_FLAG) = cls.GetValue(i)
      pData(COL.FNC_TAB) = cls.GetValue(i)
      pData(COL.REF_FNC_BUDGET_ID) = cls.GetValue(i)
      pData(COL.FNC_TYPE) = cls.GetValue(i)
      pData(COL.DETAIL_FLAG) = cls.GetValue(i)
      pData(COL.FNC_TOT_SUM_BEFORE) = Format_Money(cls.GetValue(i))
      pData(COL.FNC_TOT_SUM_AFTER) = Format_Money(cls.GetValue(i))
      pData(COL.Remark) = cls.GetValue(i)
      pData(COL.UNDERLINE_FLAG) = cls.GetValue(i)
      pData(COL.BOLD_FLAG) = cls.GetValue(i)
      pData(COL.CREATE_USER) = cls.GetValue(i)
      pData(COL.UPDATE_USER) = cls.GetValue(i)
      pData(COL.CREATE_DATETIME) = UserDateToThai(cls.GetValue(i))
      pData(COL.UPDATE_DATETIME) = UserDateToThai(cls.GetValue(i))
      pData(COL.SUB_FLAG) = cls.GetValue(i)
            
      pData(COL.ACC_CATEGORY_NAME) = GetCategoryName(pData(COL.ACC_CATEGORY_ID))
      
      
      pData(COL.FNC_BUDGET_NAME) = GenerateTabSpace(pData(COL.FNC_TAB)) & pData(COL.FNC_BUDGET_NAME)
            
      If pData(COL.Status) = "Y" Then
         pData(COL.STATUS_NAME) = "ใช้งาน"
      Else
               
         pData(COL.STATUS_NAME) = "ยกเลิก"
         If i = 0 Then pData(COL.STATUS_NAME) = "-"
      End If
      mCArray.Add pData
      
      RowcountD = val(gSaSc.SASDGetValue(rcode, "FB_D_ROW_COUNT[" & i & "]"))
      
      Set tmpArray = New CgrdArray
      Call tmpArray.Init(COL_D.count)
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, RowcountD, COL_D.count, rcode)
      
      For j = 0 To RowcountD - 1
         ReDim pData(COL_D.count) As String
         
         Call cls2.SetValue(j, "FB_D[" & i & "]")
         
         pData(COL_D.FNC_BUDGET_D_ID) = cls2.GetValue(j)
         pData(COL_D.FNC_BUDGET_ID) = cls2.GetValue(j)
         pData(COL_D.ACC_ID) = cls2.GetValue(j)
         pData(COL_D.acc_code) = cls2.GetValue(j)
         pData(COL_D.acc_name) = cls2.GetValue(j)
         pData(COL_D.CREATE_USER) = cls2.GetValue(j)
         pData(COL_D.UPDATE_USER) = cls2.GetValue(j)
         pData(COL_D.CREATE_DATETIME) = cls2.GetValue(j)
         pData(COL_D.UPDATE_DATETIME) = cls2.GetValue(j)
         pData(COL_D.ACC_BUDGET_YEAR) = cls2.GetValue(j)
         tmpArray.Add pData
      Next j
      
      mColl_D.Add tmpArray
      '''''''''''''''''''''''''''''
      '''''''''''''''''''''''''''''''''''''''''''''''
      RowcountD = val(gSaSc.SASDGetValue(rcode, "FB_SUM_ROW_COUNT[" & i & "]"))
      Set tmpArray = New CgrdArray
      Call tmpArray.Init(COL_SUM.count)
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, COL_SUM.count, RowcountD, rcode)
      
      For j = 0 To RowcountD - 1
         ReDim pData(COL_SUM.count) As String
         
         Call cls2.SetValue(j, "FB_SUM[" & i & "]")
         

         pData(COL_SUM.FNC_BUDGET_ID) = cls2.GetValue(j)
         pData(COL_SUM.REF_SUM_FB_ID) = cls2.GetValue(j)
         pData(COL_SUM.FNC_BUDGET_CODE) = cls2.GetValue(j)
         pData(COL_SUM.FNC_BUDGET_NAME) = cls2.GetValue(j)
         pData(COL_SUM.Status) = cls2.GetValue(j)
         pData(COL_SUM.DUP_FLAG) = cls2.GetValue(j)
         pData(COL_SUM.TYPE_FLAG) = cls2.GetValue(j)
         
         If pData(COL_SUM.TYPE_FLAG) = "A" Then
            pData(COL_SUM.TYPE_FLAG_NAME) = "รายการบวก"
         Else
            pData(COL_SUM.TYPE_FLAG_NAME) = "รายการลบ"
         End If
         
         pData(COL_SUM.SUM_ORDER) = cls2.GetValue(j)
         pData(COL_SUM.CREATE_USER) = cls2.GetValue(j)
         pData(COL_SUM.UPDATE_USER) = cls2.GetValue(j)
         pData(COL_SUM.CREATE_DATETIME) = cls2.GetValue(j)
         pData(COL_SUM.UPDATE_DATETIME) = cls2.GetValue(j)
         
         pData(COL_SUM.REF_REPORT_CODE) = cls2.GetValue(j)
         pData(COL_SUM.REF_REPORT_NAME) = cls2.GetValue(j)
         
         tmpArray.Add pData
   
      Next j
      mColl_SUM.Add tmpArray
      
   Next i
   
   cboOfficer(0).Text = oldSignName1
   txtPosition(0).Text = oldSignPos1
   cboOfficer(1).Text = oldSignName2
   txtPosition(1).Text = oldSignPos2
   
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

Private Sub SetControlDetail(val As Boolean)
On Error GoTo ErrHandle
   
   txtFncBudgetCode.Locked = Not val
   txtFncBudgetName.Locked = Not val
   cboCategory.Enabled = val
   cboFncTab.Enabled = val
   cboUnderLine.Enabled = val
   chkBold.Enabled = val
   cboFncType.Enabled = val
   ChkStatus.Enabled = val
   txtRemark.Locked = Not val
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlDetail")
   Err.Raise gErrhandler.LastErrNo, "SetControlDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetButtonFncDetail(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   If sMode = Ready And mArray_D.ItemCount <= 0 Then sMode = Initial
   iMode_fncD = sMode
   Select Case sMode
      Case Initial, Accept
         If sMode = Initial Then
            If mCArray(grdData.row, COL.SUB_FLAG) = "1" Then
               cmdAddFncDetail.Enabled = False
               cmdAddFncDetail.Visible = False
               cmdCopyFncDetail.Visible = False
            Else
               cmdAddFncDetail.Enabled = cBoolTag(cmdAddFncDetail.tag)
               cmdAddFncDetail.Visible = True
               cmdCopyFncDetail.Visible = True
            End If
         Else
            cmdCopyFncDetail.Visible = False
            cmdAddFncDetail.Enabled = False
            cmdAddFncDetail.Visible = False
         End If
         
         cmdDeleteFncDetail.Visible = False
         cmdSaveFncDetail.Visible = False
         cmdCancelFncDetail.Visible = False
         grdData_D.Enabled = True
         txtAccYear.Locked = True
         txtAccount_Code.Locked = True
         cmdAccount.Enabled = False
         Call EnableControlFncDetail(False)
      Case Add, edit
         cmdAddFncDetail.Visible = True
         cmdCopyFncDetail.Visible = True
         cmdCopyFncDetail.Enabled = cBoolTag(cmdCopyFncDetail.tag)
         cmdAddFncDetail.Enabled = False
         cmdCopyFncDetail.Visible = False
         cmdDeleteFncDetail.Visible = False
         cmdSaveFncDetail.Visible = True
         cmdCancelFncDetail.Visible = True
         grdData_D.Enabled = False
         txtAccYear.Locked = False
         txtAccount_Code.Locked = False
         cmdAccount.Enabled = True
         Call EnableControlFncDetail(True)
      Case Ready
         cmdCopyFncDetail.Visible = True
         If mCArray(grdData.row, COL.SUB_FLAG) = "1" Then
            cmdAddFncDetail.Enabled = False
            cmdAddFncDetail.Visible = False
            cmdDeleteFncDetail.Enabled = False
            cmdDeleteFncDetail.Visible = False
         Else
            cmdAddFncDetail.Enabled = cBoolTag(cmdAddFncDetail.tag)
            cmdAddFncDetail.Visible = True
            cmdDeleteFncDetail.Enabled = cBoolTag(cmdDeleteFncDetail.tag)
            cmdDeleteFncDetail.Visible = True
         End If
         cmdSaveFncDetail.Visible = False
         cmdCancelFncDetail.Visible = False
         grdData_D.Enabled = True
         cmdAccount.Enabled = False
         txtAccYear.Locked = True
         txtAccount_Code.Locked = True
         Call EnableControlFncDetail(False)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonFncDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButtonFncDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetButtonSum(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   If sMode = Ready And mArray_SUM.ItemCount <= 0 Then sMode = Initial
   imode_sum = sMode
   Select Case sMode
      Case Initial, Accept
         If sMode = Initial Then
            cmdSumAdd.Visible = True
            cmdSumAdd.Enabled = cBoolTag(cmdSumAdd.tag)
         Else
            cmdSumAdd.Visible = False
            cmdSumAdd.Enabled = False
         End If
         cmdSumEdit.Visible = False
         cmdSumEdit.Enabled = False
         cmdSumDel.Visible = False
         cmdSumDel.Enabled = False
         cmdSumSave.Visible = False
         cmdSumSave.Enabled = False
         cmdSumCancel.Visible = False
         cmdSumCancel.Enabled = False
         Call EnableControlFncSum(False)
      Case Add, edit
         cmdSumSave.Visible = True
         cmdSumSave.Enabled = True
         cmdSumCancel.Visible = True
         cmdSumCancel.Enabled = True
         cmdSumDel.Visible = False
         cmdSumDel.Enabled = False
         Call EnableControlFncSum(True)
         If sMode = Add Then
            cmdSumAdd.Visible = True
            cmdSumAdd.Enabled = False
            cmdSumEdit.Visible = False
         Else
            txtSumReportCode.Locked = True
            txtSumReportName.Locked = True
            cmdSumReport.Enabled = False
            txtSumBudgetCode.Locked = True
            cmdSumBudget.Enabled = False
            cmdSumAdd.Visible = False
            cmdSumEdit.Visible = True
            cmdSumEdit.Enabled = False
            txtSumBudgetCode.Locked = True
            cmdSumBudget.Enabled = False
         End If
         grdData_SUM.Enabled = False
      Case Ready
         cmdSumAdd.Visible = True
         cmdSumAdd.Enabled = cBoolTag(cmdSumAdd.tag)
         cmdSumDel.Visible = True
         cmdSumDel.Enabled = cBoolTag(cmdSumDel.tag)
         cmdSumSave.Visible = False
         cmdSumSave.Enabled = False
         cmdSumCancel.Visible = False
         cmdSumCancel.Enabled = False
         cmdSumEdit.Visible = True
         cmdSumEdit.Enabled = cBoolTag(cmdSumEdit.tag)
         Call EnableControlFncSum(False)
         grdData_SUM.Enabled = True
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonSum")
   Err.Raise gErrhandler.LastErrNo, "SetButtonSum", gErrhandler.LastErrMsg
End Sub

Private Sub SetButtonSign(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   If sMode = Ready And mCArray.ItemCount <= 0 Then sMode = Initial
   
   imode_sign = sMode
   Select Case sMode
      Case Initial, Accept
         If sMode = Initial Then
            cndEditSign.Visible = True
            cndEditSign.Enabled = cBoolTag(cndEditSign.tag)
         Else
            cndEditSign.Visible = False
            cndEditSign.Enabled = False
         End If
         cmdSaveSign.Visible = False
         cmdSaveSign.Enabled = False
         cmdCancelSign.Visible = False
         cmdCancelSign.Enabled = False
         Call EnableControlFncSign(False)
         
      Case Add, edit
         cmdSaveSign.Visible = True
         cmdSaveSign.Enabled = True
         cmdCancelSign.Visible = True
         cmdCancelSign.Enabled = True
         Call EnableControlFncSign(True)
         
         cndEditSign.Visible = True
         cndEditSign.Enabled = False
         cboOfficer(0).Enabled = True
         txtPosition(0).Enabled = True
         cboOfficer(1).Enabled = True
         txtPosition(1).Enabled = True
         
      Case Ready
         cmdSaveSign.Visible = False
         cmdSaveSign.Enabled = False
         cmdCancelSign.Visible = False
         cmdCancelSign.Enabled = False
         cndEditSign.Visible = True
         cndEditSign.Enabled = cBoolTag(cmdSumEdit.tag)
         Call EnableControlFncSign(False)

   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonSign")
   Err.Raise gErrhandler.LastErrNo, "SetButtonSign", gErrhandler.LastErrMsg
End Sub

Private Sub SetButtonDetail(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   If sMode = Ready And mCArray.ItemCount <= 0 Then sMode = Initial
   
   Select Case sMode
      Case Initial, Accept
         If sMode = Initial Then
            cmdAddDetail.Visible = True
            cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag)
            cmdCopyDetail.Visible = True
            cmdCopyDetail.Enabled = cBoolTag(cmdCopyDetail.tag)
         Else
            cmdAddDetail.Visible = False
            cmdCopyDetail.Visible = False
         End If
         cmdEditDetail.Visible = False
         cmdDeleteDetail.Visible = False
         cmdSaveDetail.Visible = False
         cmdCancelDetail.Visible = False
         
         SetControlDetail (False)
         Call SetButtonFncDetail(sMode)
         Call SetButtonSum(sMode)
         Call SetButtonSign(sMode)
         
      Case Add, edit
         cmdAdd.Visible = False
         SetControlDetail (True)
         If sMode = Add Then
            cmdAddDetail.Visible = True
            cmdAddDetail.Enabled = False
            cmdEditDetail.Visible = False
         Else
            cmdEditDetail.Visible = True
            cmdEditDetail.Enabled = False
            cmdAddDetail.Visible = False
            cboFncType.Enabled = False
            If ChkDupFlag Then
            
            End If
'            If mCArray(grdData.row, COL.DUP_FLAG) = "Y" Then
'               txtFncBudgetCode.Locked = True
'               txtFncBudgetName.Locked = True
'            End If
         End If
         cmdDeleteDetail.Visible = False
         cmdSaveDetail.Visible = True
         cmdCancelDetail.Visible = True
         Call SetButtonFncDetail(Accept)
         Call SetButtonSum(Accept)
         Call SetButtonSign(Accept)
         cmdCopyDetail.Visible = False
         
      Case Ready
         cmdSaveDetail.Visible = False
         cmdCancelDetail.Visible = False
         If mCArray(grdData.row, COL.SUB_FLAG) = "2" Then
            cmdCopyDetail.Visible = False
            cmdCopyDetail.Enabled = False
            cmdAddDetail.Enabled = False
            cmdAddDetail.Visible = False
         Else
            cmdCopyDetail.Visible = True
            cmdCopyDetail.Enabled = cBoolTag(cmdCopyDetail.tag)
            cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag)
            cmdAddDetail.Visible = True
         End If
         SetControlDetail (False)
         If mCArray.ItemCount <= 0 Then
            cmdEditDetail.Visible = False
            cmdDeleteDetail.Visible = False
         Else
'            If mCArray(grdData.row, COL.SUB_FLAG) = "2" Then
'               cmdEditDetail.Visible = True
'               cmdDeleteDetail.Visible = False
'               cmdEditDetail.Enabled = cBoolTag(cmdEditDetail.tag)
'               cmdDeleteDetail.Enabled = False
'            Else
               cmdEditDetail.Visible = True
               cmdDeleteDetail.Visible = True
               cmdEditDetail.Enabled = cBoolTag(cmdEditDetail.tag)
               cmdDeleteDetail.Enabled = cBoolTag(cmdDeleteDetail.tag)
'            End If
         End If
         Call SetButtonFncDetail(Ready)
         Call SetButtonSum(Ready)
         Call SetButtonSign(Ready)
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButtonDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(sMode As Enum_ScrMode, Optional bSetButtonDetail As Boolean = True)
On Error GoTo ErrHandle
   iMode = sMode
   
   Select Case sMode
      Case Initial, Accept
             If sMode = Initial Then
                cmdAdd.Visible = True
             Else
                cmdAdd.Visible = False
             End If
             
            txtYear.Locked = False
            cmdOrder.Visible = False
            cmdDelRpt.Visible = False
            cmdProgress.Visible = False
            txtReportCode.Locked = False
            cmdReport.Enabled = True
            cmdPrint.Visible = False
            
      Case Add, edit
            txtYear.Locked = False
            cmdOrder.Enabled = False
            cmdDelRpt.Enabled = False
            cmdProgress.Enabled = False
            cmdPrint.Enabled = False
            txtReportCode.Locked = True
            cmdReport.Enabled = False
            grdData.Enabled = False
            cmdPrint.Visible = False
            cmdAddDetail.Enabled = False
            
      Case Ready
            cmdAdd.Visible = False
            txtYear.Locked = False
            cmdOrder.Visible = True
            cmdDelRpt.Visible = True
            cmdProgress.Visible = True
            txtReportCode.Locked = False
            cmdReport.Enabled = True
            grdData.Enabled = True
            cmdPrint.Visible = True
   End Select
   If bSetButtonDetail Then Call SetButtonDetail(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function AddVarFncSum(pSASD As Long) As Boolean
On Error GoTo ErrHandle

Dim Status As String
Dim typeFlag As String


AddVarFncSum = False
   
   If val(chkSumStatus.value) <> 0 Then
      Status = "Y"
   Else
      Status = "N"
   End If
   
   If optM Then
      typeFlag = "S"
   Else
      typeFlag = "A"
   End If
         
   Call AddVar(pSASD)
   If Not SASDAddVar(gSaSc, pSASD, "REF_SUM_FB_ID", txtSumBudgetCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_BUDGET_ID", mCArray(grdData.row, COL.FNC_BUDGET_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TYPE_FLAG", typeFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT


AddVarFncSum = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarFncSum")
   Err.Raise gErrhandler.LastErrNo, "AddVarFncSum", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim Status As String
Dim fncType As String
Dim fncTab As String
Dim underlineFlag As String
Dim boldFlag As String

   AddVar = False
   
   If val(ChkStatus.value) <> 0 Then
      Status = "Y"
   Else
      Status = "N"
   End If
   
   If val(chkBold.value) <> 0 Then
      boldFlag = "Y"
   Else
      boldFlag = "N"
   End If
   
   
   Select Case cboUnderLine.Text
      Case UNDERLINE_D: underlineFlag = "D"
      Case UNDERLINE_N: underlineFlag = "N"
      Case UNDERLINE_S: underlineFlag = "S"
   End Select
   
   Select Case cboFncTab.Text
      Case FNC_TAB_0: fncTab = "0"
      Case FNC_TAB_1: fncTab = "1"
      Case FNC_TAB_2: fncTab = "2"
      Case FNC_TAB_3: fncTab = "3"
   End Select
   cboFncType.listindex = GetListIndexByText(cboFncType)
   Select Case cboFncType.Text
      Case FNC_TYPE_M: fncType = "M"
      Case FNC_TYPE_D: fncType = "D"
      Case FNC_TYPE_S: fncType = "S"
      Case Else: fncType = ""
   End Select
      
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "UNDERLINE_FLAG", underlineFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOLD_FLAG", boldFlag) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REF_FNC_BUDGET_ID", mCArray(grdData.row, COL.FNC_BUDGET_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_BUDGET_ID", mCArray(grdData.row, COL.FNC_BUDGET_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CATEGORY_ID", GetCategoryId(cboCategory)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", Trim$(txtReportCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_BUDGET_CODE", Trim$(txtFncBudgetCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_BUDGET_NAME", Trim$(txtFncBudgetName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", txtAccount_Code.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_TYPE", fncType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_TAB", fncTab) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", txtRemark.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_BUDGET_D_ID", mArray_D(grdData_D.row, COL_D.FNC_BUDGET_D_ID)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_BUDGET_YEAR", txtAccYear.Text) Then GoTo BEFORE_EXIT
'1.    M  BUDGET_YEAR ปีงบประมาณ
'2.    M  FNC_BUDGET_ID  รหัสอ้างอิงประเภทรายการที่ใช้ในการแสดงงบ
'3.    M  ACC_ID   รหัสอ้างอิงบัญชีเงินทุนฯ
'4.    M  USER_NAME   ผู้สร้าง


   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function DeleteReport() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

DeleteReport = False

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", Trim$(txtReportCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
  If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_DelFB", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT


DeleteReport = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

DeleteData = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_DelFinancialBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT


DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

UpdateData = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_UpdFinancialBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT


UpdateData = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function
Private Function PrepareFB() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
PrepareFB = False
   
   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_PrepareFB", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

PrepareFB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "PrepareFB")
   Err.Raise gErrhandler.LastErrNo, "PrepareFB", gErrhandler.LastErrMsg
End Function

Private Function InsertDataFncSum() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
InsertDataFncSum = False

   pSASD = gSaSc.SASDAlloc
   If Not AddVarFncSum(pSASD) Then GoTo BEFORE_EXIT
      
   If imode_sum = Add Then
      If Not CallService(gSaSc, "A5_InsFinancialBudgetSum", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else
      If Not CallService(gSaSc, "A5_UpdFinancialBudgetSum", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   End If

InsertDataFncSum = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
   Call gErrhandler.LogError(MODULE_NAME, "InsertDataFncSum")
   Err.Raise gErrhandler.LastErrNo, "InsertDataFncSum", gErrhandler.LastErrMsg
End Function

Private Function InsertDataFncDetail() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
InsertDataFncDetail = False

   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_InsFinancialBudgetD", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT


InsertDataFncDetail = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertDataFncDetail")
   Err.Raise gErrhandler.LastErrNo, "InsertDataFncDetail", gErrhandler.LastErrMsg
End Function

Private Function DeleteFncSum() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
DeleteFncSum = False
   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_SUM_FB_ID", mArray_SUM(grdData_SUM.row, COL_SUM.REF_SUM_FB_ID)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_DelFinancialBudgetSum", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

DeleteFncSum = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteFncSum")
   Err.Raise gErrhandler.LastErrNo, "DeleteFncSum", gErrhandler.LastErrMsg
End Function

Private Function DeleteFncDetail() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
DeleteFncDetail = False
   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_DelFinancialBudgetD", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT


DeleteFncDetail = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteFncDetail")
   Err.Raise gErrhandler.LastErrNo, "DeleteFncDetail", gErrhandler.LastErrMsg
End Function

Private Function A5_ProcessFBSum(sumflag As String) As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
A5_ProcessFBSum = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUM_FLAG", sumflag) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_ProcessFBSum", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Call GetResMsg(0, GetMsg(COMPLETE, cmdProgress.Caption), , vbInformation, MSG_TITLE_INFORMATION)

A5_ProcessFBSum = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A5_ProcessFBSum")
   Err.Raise gErrhandler.LastErrNo, "A5_ProcessFBSum", gErrhandler.LastErrMsg
End Function

Private Function CopyFB_D(SRH_BUDGET_YEAR As String, SRH_FNC_BUDGET_ID As String) As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
CopyFB_D = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   


   If Not SASDAddVar(gSaSc, pSASD, "SRH_FNC_BUDGET_ID", SRH_FNC_BUDGET_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_BUDGET_YEAR", SRH_BUDGET_YEAR) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_InsFBDCopyD", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

CopyFB_D = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CopyFB_D")
   Err.Raise gErrhandler.LastErrNo, "CopyFB_D", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

InsertData = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_InsFinancialBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
 
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT


InsertData = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdFinancialSign() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
UpdFinancialSign = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", Trim$(txtReportCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_NAME", txtReportName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_NAME1", cboOfficer(0).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_POS1", txtPosition(0).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_NAME2", cboOfficer(1).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_POS2", txtPosition(1).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_UpdFinancialSign", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   UpdFinancialSign = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
   Call gErrhandler.LogError(MODULE_NAME, "UpdFinancialSign")
   Err.Raise gErrhandler.LastErrNo, "UpdFinancialSign", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   If Trim$(txtFncBudgetCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFncBudgetCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFncBudgetCode.Enabled Then txtFncBudgetCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtFncBudgetCode.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblFncBudgetCode.Caption, " [ต้องเท่ากับ 3 ตัวอีกษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFncBudgetCode.Enabled Then txtFncBudgetCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtFncBudgetName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFncBudgetName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFncBudgetName.Enabled Then txtFncBudgetName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtFncBudgetName.Text)) > 250 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblFncBudgetName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFncBudgetName.Enabled Then txtFncBudgetName.SetFocus
      GoTo BEFORE_EXIT
   End If

   
   If Trim$(cboFncType.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทรายการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboFncType.Enabled Then cboFncType.SetFocus
      GoTo BEFORE_EXIT
   End If
   If iMode = Add Then
      cboFncType.listindex = GetListIndexByText(cboFncType)
      If cboFncType.listindex = -1 And cboFncType.ListCount > 0 And cboFncType.Text <> FNC_TYPE_S Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ประเภทรายการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If cboFncType.Enabled Then cboFncType.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If cboFncType.Text <> FNC_TYPE_S Then
      If Trim$(cboCategory.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblCategory.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If cboCategory.Enabled Then cboCategory.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   

   If Trim$(cboFncTab.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ระยะ Tab"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboFncTab.Enabled Then cboFncTab.SetFocus
      GoTo BEFORE_EXIT
   End If


   If Trim$(cboUnderLine.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เส้นใต้"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboUnderLine.Enabled Then cboUnderLine.SetFocus
      GoTo BEFORE_EXIT
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub Set_TabMenu()
On Error GoTo ErrHandle
   Dim i As Long
   
   With stbMenu
      Call .AddMenu("รายละเอียดรายการที่ใช้แสดงงบ")
      Call .AddMenu("รายละเอียดรหัสบัญชีที่ใช้แสดงงบ")
      Call .AddMenu("รายละเอียดผลรวมของรายการที่ใช้แสดงงบ")
      Call .AddMenu("ผู้ลงนาม")
   End With
   
   For i = 0 To fraDetail.count - 1
      fraDetail(i).BackColor = COLOR_TAB_PANEL
      fraDetail(i).Left = 90
      fraDetail(i).Top = 3855
      fraDetail(i).Width = 11505
      fraDetail(i).height = 2145
   Next i
   
   Call stbMenu.Click_Tab(0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Function GetAccount() As Boolean
On Error GoTo ErrHandle

   Dim accId As String
   Dim accCode As String
   Dim accName As String
         
  GetAccount = False
   
   If Not AccValidate_Lengh(txtAccYear.Text, lblAccYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtAccYear.Visible And txtAccYear.Enabled Then txtAccYear.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not GetAccountLookup(Trim$(txtAccYear.Text), Trim$(txtAccount_Code.Text), accId, accCode, accName, , "Y") Then GoTo BEFORE_EXIT

   txtAccount_Code.Text = accCode
   txtAccount_Name.Text = accName
   txtAccount_Code.tag = accId
   
   GetAccount = True
   
BEFORE_EXIT:
   mLock.UnlockUI
   If txtAccount_Code.Visible And txtAccount_Code.Enabled Then txtAccount_Code.SetFocus
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetAccount")
   Err.Raise gErrhandler.LastErrNo, "GetAccount", gErrhandler.LastErrMsg
End Function

Private Sub LockAllControl(currentTab As Long)
On Error GoTo ErrHandle
   txtYear.Locked = True
   cmdAdd.Enabled = False
   cmdOrder.Enabled = False
   cmdDelRpt.Enabled = False
   cmdProgress.Enabled = False
   cmdPrint.Enabled = False
   cmdShowData.Enabled = False
   grdData.Enabled = False
   cmdReport.Enabled = False
   stbMenu.Enabled = False
   txtReportCode.Locked = True
   Select Case currentTab
      Case 1
         cmdAddFncDetail.Enabled = False
         cmdDeleteFncDetail.Enabled = False
         cndEditSign.Enabled = False
         Call EnableControlFncDetail(False)
         Call EnableControlFncSum(False)
         Call EnableControlFncSign(False)
      Case 2
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         cmdCopyDetail.Enabled = False
         cndEditSign.Enabled = False
         Call EnableControlFncSum(False)
         Call EnableControlFncSign(False)
      Case 3
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         cmdAddFncDetail.Enabled = False
         cmdDeleteFncDetail.Enabled = False
         cmdCopyDetail.Enabled = False
         cndEditSign.Enabled = False
         Call EnableControlFncDetail(False)
         Call EnableControlFncSign(False)
     Case 4
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         cmdCopyDetail.Enabled = False
         cmdAddFncDetail.Enabled = False
         cmdDeleteFncDetail.Enabled = False
         Call EnableControlFncDetail(False)
         Call EnableControlFncSum(False)
         
   End Select

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LockAllControl")
   Err.Raise gErrhandler.LastErrNo, "LockAllControl", gErrhandler.LastErrMsg
End Sub

Private Sub EnableCondition()
On Error GoTo ErrHandle

   cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
   cmdOrder.Enabled = cBoolTag(cmdOrder.tag)
   cmdDelRpt.Enabled = cBoolTag(cmdDelRpt.tag)
   cmdProgress.Enabled = cBoolTag(cmdProgress.tag)
   cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
   cmdShowData.Enabled = cBoolTag(cmdShowData.tag)
   grdData.Enabled = True
   cmdReport.Enabled = True
   stbMenu.Enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableCondition")
   Err.Raise gErrhandler.LastErrNo, "EnableCondition", gErrhandler.LastErrMsg
End Sub

Private Sub EnableControlFncSum(val As Boolean)
On Error GoTo ErrHandle


   txtSumReportCode.Locked = Not val
   txtSumReportName.Locked = Not val
   cmdSumReport.Enabled = val
   
   txtSumBudgetCode.Locked = Not val
   cmdSumBudget.Enabled = val
   optM.Enabled = val
   optP.Enabled = val
   chkSumStatus.Enabled = val
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControlFncSum")
   Err.Raise gErrhandler.LastErrNo, "EnableControlFncSum", gErrhandler.LastErrMsg
End Sub

Private Sub EnableControlFncSign(val As Boolean)
On Error GoTo ErrHandle

   'ข้อมูลผู้ลงนาม
   cboOfficer(0).Enabled = val
   txtPosition(0).Locked = Not val
   cboOfficer(1).Enabled = val
   txtPosition(1).Locked = Not val
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControlFncSign")
   Err.Raise gErrhandler.LastErrNo, "EnableControlFncSign", gErrhandler.LastErrMsg
End Sub

Private Sub EnableControlFncDetail(val As Boolean)
On Error GoTo ErrHandle
   
   txtAccount_Code.Locked = Not val
   cmdAccount.Enabled = val
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControlFncDetail")
   Err.Raise gErrhandler.LastErrNo, "EnableControlFncDetail", gErrhandler.LastErrMsg
End Sub

Private Function ValidateFncSign() As Boolean
On Error GoTo ErrHandle
   
   ValidateFncSign = False
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   If Trim$(cboOfficer(0).Text) <> "" And Trim$(txtPosition(0).Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSignPos1.Caption & " (คนที่ 1)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(3)
      If txtPosition(0).Enabled Then txtPosition(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboOfficer(0).Text) = "" And Trim$(txtPosition(0).Text) <> "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSignName1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(3)
      If cboOfficer(0).Enabled Then cboOfficer(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboOfficer(1).Text) <> "" And Trim$(txtPosition(1).Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSignPos2.Caption & " (คนที่ 2)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(3)
      If txtPosition(1).Enabled Then txtPosition(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboOfficer(1).Text) = "" And Trim$(txtPosition(1).Text) <> "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSignName2.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(3)
      If cboOfficer(1).Enabled Then cboOfficer(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboOfficer(0).Text) <> "" Then
        Call cls.AddCombo(cboOfficer(0), False)
   End If
   
   If Trim$(cboOfficer(1).Text) <> "" Then
        Call cls.AddCombo(cboOfficer(1), False)
   End If
   
   If Not cls.Validate Then
        GoTo BEFORE_EXIT
   End If

   'Check Duplicate
   If Trim$(cboOfficer(0).Text) <> "" And Trim$(cboOfficer(1).Text) <> "" And Trim$(cboOfficer(0).Text) = Trim$(cboOfficer(1).Text) Then
       If MsgBox("ชื่อผู้ลงนาม (คนที่ 2) ซ้ำ ต้องการบันทึกข้อมูลหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
           mLock.UnlockUI
            Call stbMenu.Click_Tab(3)
            If cboOfficer(1).Enabled Then cboOfficer(1).SetFocus
            GoTo BEFORE_EXIT
       End If
   End If

ValidateFncSign = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFncSign")
   Err.Raise gErrhandler.LastErrNo, "ValidateFncSign", gErrhandler.LastErrMsg
End Function

Private Function ValidateFncSum() As Boolean
On Error GoTo ErrHandle
ValidateFncSum = False
   Dim row As Long
   
   row = grdData_SUM.row
   
   If Trim$(txtSumBudgetCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSumBudget.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(2)
      If txtSumBudgetCode.Enabled Then txtSumBudgetCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtSumBudgetCode.Text) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblSumBudget.Caption, " [ต้องเท่ากับ 3 ตัวอีกษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(2)
      If txtSumBudgetCode.Enabled Then txtSumBudgetCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'
'   If Trim$(txtSumBudgetName.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, lblSumBudget.caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      Call stbMenu.Click_Tab(2)
'      If txtSumBudgetCode.Enabled Then txtSumBudgetCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
   If txtSumBudgetName.Text = "" Then
      If Not LoadDataSum Then
         mLock.UnlockUI
         Call stbMenu.Click_Tab(2)
         If txtSumBudgetCode.Enabled Then txtSumBudgetCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not optM.value And Not optP.value Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSumTypeFlag.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(2)
      'If optP.enabled Then optP.SetFocus
      GoTo BEFORE_EXIT
   End If

'   If Not ChkDupGridData(mArray_SUM, txtSumBudgetCode.Text, IIf(imode_sum = Add, 0, grdData_SUM.row), COL_SUM.FNC_BUDGET_CODE) Then
'      Call GetResMsg(0, GetMsg(Duplicate_Data, lblSumBudget.caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      Call stbMenu.Click_Tab(2)
'      If txtSumBudgetCode.Enabled Then txtSumBudgetCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If

ValidateFncSum = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFncSum")
   Err.Raise gErrhandler.LastErrNo, "ValidateFncSum", gErrhandler.LastErrMsg
End Function

Private Function ValidateFncDetail() As Boolean
On Error GoTo ErrHandle
   ValidateFncDetail = False
   Dim row As Long
   
   row = grdData_D.row
   
   If Not AccValidate_Lengh(txtAccYear.Text, lblAccYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtAccYear.Visible And txtAccYear.Enabled Then
         txtAccYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtAccount_Code.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAccountCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMenu.Click_Tab(1)
      If txtAccount_Code.Enabled Then txtAccount_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtAccount_Code.tag = "" Then
      If Not GetAccount Then GoTo BEFORE_EXIT
   End If
   
'   If Not ChkDupGridData(mArray_D, txtAccount_Code.Text, 0, COL_D.acc_code) Then
'      Call GetResMsg(0, GetMsg(Duplicate_Data, lblAccountCode.caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      Call stbMenu.Click_Tab(1)
'      If txtAccount_Code.Enabled Then txtAccount_Code.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   ValidateFncDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFncDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateFncDetail", gErrhandler.LastErrMsg
End Function
Private Sub ChkFncType_M_D(sFncType As String)
On Error GoTo ErrHandle
   
   If sFncType = "M" Or sFncType = "D" Then
      Call SetButton(Ready)
      Call SetButtonSum(Accept)
      
      cmdSumAdd.Enabled = False
      cmdSumDel.Enabled = False
      
      If sFncType = "D" Then
         cmdAddDetail.Enabled = False
      Else
         cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag)
      End If
      If mCArray(grdData.row, COL.SUB_FLAG) = "1" Then
         cmdAddFncDetail.Enabled = False
      Else
         cmdAddFncDetail.Enabled = cBoolTag(cmdAddFncDetail.tag)
      End If
      If mArray_D.ItemCount > 0 Then cmdDeleteFncDetail.Enabled = (iMode = Ready) And cBoolTag(cmdDeleteFncDetail.tag)

   ElseIf sFncType = "S" Then
      Call SetButton(Ready)
      Call SetButtonFncDetail(Accept)
      cmdAddFncDetail.Enabled = False
      cmdDeleteFncDetail.Enabled = False
      cmdAddDetail.Enabled = False
      cmdSumAdd.Enabled = cBoolTag(cmdSumAdd.tag)
      'If mArray_SUM.ItemCount > 0 Then cmdSumDel.Enabled = iMode = Ready

   ElseIf sFncType = "" And grdData.row = 1 Then
      Call SetButton(Ready)
      Call SetButtonFncDetail(Accept)
      Call SetButtonSum(Accept)
      cmdEditDetail.Enabled = False
      cmdDeleteDetail.Enabled = False
   ElseIf sFncType <> "" Then
      Call SetButton(Ready)
   Else
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkFncType_M_D")
   Err.Raise gErrhandler.LastErrNo, "ChkFncType_M_D", gErrhandler.LastErrMsg
End Sub
Private Sub ChkFncType(sFncType As String)
On Error GoTo ErrHandle
   Dim row As Long
   row = grdData.row
   cboFncType.Clear
   
   cmdAddDetail.Enabled = cBoolTag(cmdAddDetail.tag) And (iMode = Initial Or iMode = Ready)
   If row = 1 Then 'And sFncType <> "" Then
      Call cboFncType.AddItem(FNC_TYPE_M)
      Call cboFncType.AddItem(FNC_TYPE_S)
      cboFncType.listindex = 0
      cboFncType.Text = FNC_TYPE_M
   ElseIf sFncType = "M" Then
      Call cboFncType.AddItem(FNC_TYPE_D)
      cboFncType.listindex = 0
      cboFncType.Text = FNC_TYPE_D
   Else
      Call cboFncType.AddItem(FNC_TYPE_M)
      Call cboFncType.AddItem(FNC_TYPE_D)
      Call cboFncType.AddItem(FNC_TYPE_S)
      If sFncType = "D" Then
         cboFncType.listindex = 1
         cboFncType.Text = FNC_TYPE_D
      Else
         cboFncType.Text = ""
         cmdAddDetail.Enabled = False
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkFncType")
   Err.Raise gErrhandler.LastErrNo, "ChkFncType", gErrhandler.LastErrMsg
End Sub


Private Function ChkDupFlag() As Boolean
Dim row As Long
   
   row = grdData.row
   
   If mCArray(row, COL.DUP_FLAG) = "Y" Then
      txtFncBudgetCode.Locked = True
'      txtFncBudgetName.Locked = True
   End If
End Function


Private Function LoadDataSum(Optional retCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData() As String
Dim cls As clsPipeData
LoadDataSum = False

  pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPORT_CODE", txtReportCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FNC_BUDGET_CODE", txtSumBudgetCode.Text) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A5_LstFBForSum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   retCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblSumBudget.Caption) Then GoTo BEFORE_EXIT

   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.FNC_BUDGET_CODE, "FNC_BUDGET_CODE")
   Call cls.SetValue(COL.FNC_BUDGET_ID, "FNC_BUDGET_ID")
   Call cls.SetValue(COL.FNC_BUDGET_NAME, "FNC_BUDGET_NAME")

   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      txtSumBudgetCode.Text = cls.GetValue(COL.FNC_BUDGET_CODE)
      txtSumBudgetName.Text = cls.GetValue(COL.FNC_BUDGET_NAME)
      txtSumBudgetCode.tag = cls.GetValue(COL.FNC_BUDGET_ID)
   Next i
   
   LoadDataSum = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSum")
   Err.Raise gErrhandler.LastErrNo, "LoadDataSum", gErrhandler.LastErrMsg
End Function

