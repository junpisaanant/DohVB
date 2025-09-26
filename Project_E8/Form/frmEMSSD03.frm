VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSD03 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7395
   ClientLeft      =   -180
   ClientTop       =   2505
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7395
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   430
      Left            =   90
      TabIndex        =   46
      Top             =   6720
      Width           =   11505
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   4380
         TabIndex        =   34
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   1485
         TabIndex        =   32
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   2940
         TabIndex        =   33
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   35
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   0
         TabIndex        =   31
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   36
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   37
         Top             =   0
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6700
      Left            =   90
      TabIndex        =   38
      Top             =   0
      Width           =   11550
      Begin VB.Frame fra_Top 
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
         Height          =   660
         Left            =   60
         TabIndex        =   53
         Top             =   120
         Width           =   11445
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   345
            Left            =   11010
            TabIndex        =   2
            Top             =   25
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   8805
            TabIndex        =   1
            Top             =   40
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   5340
            TabIndex        =   0
            TabStop         =   0   'False
            Top             =   40
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "***** อนุมัติแล้วนะครับ *****"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   195
            Left            =   8790
            TabIndex        =   69
            Top             =   390
            Width           =   2175
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงเลขที่บันทึก จน.5 "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   7110
            TabIndex        =   55
            Top             =   100
            Width           =   1650
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3915
            TabIndex        =   54
            Top             =   100
            Width           =   1350
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายการครุภัณฑ์"
         Height          =   4350
         Left            =   120
         TabIndex        =   45
         Top             =   780
         Width           =   11300
         Begin VB.ComboBox cboReason 
            Height          =   315
            ItemData        =   "frmEMSSD03.frx":0000
            Left            =   2460
            List            =   "frmEMSSD03.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   9
            Top             =   3270
            Width           =   1635
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   345
            Left            =   9975
            TabIndex        =   16
            Top             =   2550
            Width           =   1215
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2300
            Left            =   90
            TabIndex        =   3
            Top             =   220
            Width           =   11100
            _ExtentX        =   19579
            _ExtentY        =   4048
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
            FormatStyle(1)  =   "frmEMSSD03.frx":0004
            FormatStyle(2)  =   "frmEMSSD03.frx":0160
            FormatStyle(3)  =   "frmEMSSD03.frx":0210
            FormatStyle(4)  =   "frmEMSSD03.frx":02C4
            FormatStyle(5)  =   "frmEMSSD03.frx":039C
            FormatStyle(6)  =   "frmEMSSD03.frx":0454
            ImageCount      =   0
            PrinterProperties=   "frmEMSSD03.frx":0534
         End
         Begin EMS.SmartTextBox txtTypeName 
            Height          =   315
            Left            =   3480
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   2580
            Width           =   3195
            _ExtentX        =   5636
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
         Begin EMS.SmartTextBox txtCurrentPrice 
            Height          =   315
            Left            =   8760
            TabIndex        =   14
            Top             =   3615
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtOpinionRemark 
            Height          =   315
            Left            =   2460
            TabIndex        =   15
            Top             =   3953
            Width           =   8250
            _ExtentX        =   14552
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   5000
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   3270
            Width           =   825
            _ExtentX        =   1455
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtPrice 
            Height          =   315
            Left            =   8760
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   3270
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtTypeCode 
            Height          =   315
            Left            =   2460
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   2580
            Width           =   1005
            _ExtentX        =   1773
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
         Begin EMS.SmartTextBox txtOffEqName 
            Height          =   315
            Left            =   3480
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   2925
            Width           =   3195
            _ExtentX        =   5636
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
         Begin EMS.SmartTextBox txtOffEqCode 
            Height          =   315
            Left            =   2460
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   2925
            Width           =   1005
            _ExtentX        =   1773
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
         Begin EMS.SmartTextBox txtLastSalePrice 
            Height          =   315
            Left            =   2460
            TabIndex        =   13
            Top             =   3615
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtUnitName 
            Height          =   315
            Left            =   5850
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   3270
            Width           =   825
            _ExtentX        =   1455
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
            Left            =   8760
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   2925
            Width           =   1950
            _ExtentX        =   3440
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7460
            TabIndex        =   70
            Top             =   2985
            Width           =   1200
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4470
            TabIndex        =   65
            Top             =   3675
            Width           =   285
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10820
            TabIndex        =   64
            Top             =   3675
            Width           =   285
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10820
            TabIndex        =   63
            Top             =   3330
            Width           =   285
         End
         Begin VB.Label lblAsset 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ครุภัณฑ์ฯ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1730
            TabIndex        =   62
            Top             =   2985
            Width           =   645
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ความเห็นคณะกรรมการฯ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   635
            TabIndex        =   59
            Top             =   3330
            Width           =   1740
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาซื้อหรือได้มา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7455
            TabIndex        =   58
            Top             =   3330
            Width           =   1200
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รวมราคาขายทอดตลาดครั้งสุดท้าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   50
            TabIndex        =   57
            Top             =   3675
            Width           =   2325
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4420
            TabIndex        =   56
            Top             =   3330
            Width           =   495
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ความเห็น"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1695
            TabIndex        =   52
            Top             =   4013
            Width           =   675
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาที่เหลือในปัจจุบัน"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   7125
            TabIndex        =   51
            Top             =   3675
            Width           =   1530
         End
         Begin VB.Label lblType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทครุภัณฑ์ฯ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1175
            TabIndex        =   50
            Top             =   2640
            Width           =   1200
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   40
         Top             =   6300
         Width           =   11310
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3960
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   30
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   9675
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   30
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   1080
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   30
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   6705
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   30
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2790
            TabIndex        =   44
            Top             =   75
            Width           =   1140
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   0
            TabIndex        =   43
            Top             =   75
            Width           =   1050
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5625
            TabIndex        =   42
            Top             =   75
            Width           =   1050
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8280
            TabIndex        =   41
            Top             =   75
            Width           =   1365
         End
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   1
         Left            =   11000
         Picture         =   "frmEMSSD03.frx":070C
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   5170
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   9780
         TabIndex        =   19
         Top             =   5170
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   3240
         TabIndex        =   17
         Top             =   5170
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   0
         Left            =   4425
         Picture         =   "frmEMSSD03.frx":0E0C
         Style           =   1  'Graphical
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   5170
         Width           =   375
      End
      Begin EMS.SmartTextBox txtPosition1 
         Height          =   315
         Left            =   1950
         TabIndex        =   24
         Top             =   5880
         Width           =   2445
         _ExtentX        =   4313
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
      Begin EMS.SmartTextBox txtPosition2 
         Height          =   315
         Left            =   5490
         TabIndex        =   25
         Top             =   5880
         Width           =   2445
         _ExtentX        =   4313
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
      Begin EMS.SmartTextBox txtPosition3 
         Height          =   315
         Left            =   8955
         TabIndex        =   26
         Top             =   5880
         Width           =   2445
         _ExtentX        =   4313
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
      Begin EMS.ComboSelect cboCommitee3 
         Height          =   315
         Left            =   8955
         TabIndex        =   23
         Top             =   5520
         Width           =   2445
         _ExtentX        =   4313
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
         Left            =   5490
         TabIndex        =   22
         Top             =   5520
         Width           =   2445
         _ExtentX        =   4313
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
         TabIndex        =   21
         Top             =   5520
         Width           =   2445
         _ExtentX        =   4313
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
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   8265
         TabIndex        =   68
         Top             =   5940
         Width           =   645
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   4815
         TabIndex        =   67
         Top             =   5940
         Width           =   645
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   1275
         TabIndex        =   66
         Top             =   5940
         Width           =   645
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สอบหาข้อเท็จจริง "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   720
         TabIndex        =   61
         Top             =   5710
         Width           =   1215
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่แต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   165
         TabIndex        =   60
         Top             =   5230
         Width           =   2985
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   8220
         TabIndex        =   49
         Top             =   5580
         Width           =   705
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   4755
         TabIndex        =   48
         Top             =   5580
         Width           =   705
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประธานคณะกรรมการ"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   345
         TabIndex        =   47
         Top             =   5520
         Width           =   1530
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ  "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   9030
         TabIndex        =   39
         Top             =   5230
         Width           =   780
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         Height          =   5430
         Left            =   45
         Top             =   870
         Width           =   11445
      End
   End
End
Attribute VB_Name = "frmEMSSD03"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD03"
Private Const SCREEN_ID_OFFICE = "EMSSD03"
Private Const SCREEN_ID_SURVEY = "EMSSD12"
Private Const TITLE_NAME = "การตรวจสอบครุภัณฑ์{ProductType} เพื่อจำหน่าย (จน.6)"
Private Const LBL_TYPE = "ประเภทครุภัณฑ์{ProductType}"
Private Const LBL_ASSET = "ครุภัณฑ์{ProductType}"
Private Const GRD_ASSET_NAME = "ชื่อครุภัณฑ์{ProductType}"
Private Const KEY_PRODUCT_TYPE = "{ProductType}"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_JN6_EST_DATE = 0
Private Const CONST_JN6_DOC_DATE = 1

Private Const CONST_SERVICE_OPT_GET_SHOW = "S"
Private Const CONST_SERVICE_OPT_GET_ADD = "A"

Private Const CONST_SV_OPT_UPDATE = "E"
Private Const CONST_SV_OPT_DELETE = "D"

Private Enum GCOL
   ' ------ Grid Columns
   C_ORDER_NO = 0
   
   C_OFF_EQ_TYPE_NAME
   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   
   C_OFF_EQ_NO
   
   C_QUANTITY_D ' For Display
   C_UNIT_SHORT_NAME
   
   ' ----- For Display
   C_UNIT_PRICE_D
   C_CURRENT_PRICE_D
   C_LAST_SALES_PRICE_D
   C_FLAG_DISPOSAL_D
   
   C_OPINION_REMARK
   
   ' ---- Hidden Data
   C_JN5_D_ID
   C_ASSET_OFF_EQ_ID
   
   C_FLAG_DISPOSAL ' Internal Data
   C_FLAG_APPROVE_D
   
   C_OFF_EQ_TYPE_CODE
   C_ASSET_OFF_EQ_CODE
   
   C_OFF_EQ_ID
   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_CODE
   
   C_OFF_EQ_MODEL
   
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_SERIAL_NO
   C_OFF_EQ_TYPE_ID

   C_UNIT_CODE
   C_UNIT_ID
   
   C_QUANTITY
   C_UNIT_PRICE
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   
   C_LAST_SALES_PRICE_OLD

   C_COUNT
End Enum

Public Event UnloadForm()

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode

Private mJN5_ID As String
Private mJN5_DocNo As String
Private mJN5_DocDate As String
Private mFlag_Yearly As String

Private mObjectCode As String
Private mProductType As String
Private mTitleName As String
Private mScreenID As String
Private mGrdAssetName As String

Public Property Let ObjectCode(pValue As String)
   mObjectCode = pValue
End Property

Public Property Let ProductType(pValue As String)
   mProductType = pValue
End Property

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim lngI As Long
   Dim sServiceName As String
   
   Dim pData() As String
   Dim cls As clsPipeData
   
   LoadData = False
   
   sServiceName = "E13_GetJN6"
   
   mCArray.Clear

   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   
   If mJN5_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   ElseIf mJN5_DocNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mJN5_DocNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> mJN5_ID && mJN5_DocNo are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   '---- Output Data
   mJN5_ID = SASDGetValue(gSaSc, lngSout, "JN5_ID")
   mJN5_DocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   mJN5_DocDate = ThaiDate(SASDGetValue(gSaSc, lngSout, "DOC_DATE"))
   mFlag_Yearly = SASDGetValue(gSaSc, lngSout, "FLAG_YEARLY")
   
   txtDocNo.Text = mJN5_DocNo
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   
   MskDate(CONST_JN6_EST_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN6_ESTABLISH_DATE"), , True)
   MskDate(CONST_JN6_DOC_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN6_DOC_DATE"), , True)
   
   cboCommitee1.Text = SASDGetValue(gSaSc, lngSout, "JN6_COMMITTEE_NAME1")
   cboCommitee2.Text = SASDGetValue(gSaSc, lngSout, "JN6_COMMITTEE_NAME2")
   cboCommitee3.Text = SASDGetValue(gSaSc, lngSout, "JN6_COMMITTEE_NAME3")
   
   txtPosition1.Text = SASDGetValue(gSaSc, lngSout, "JN6_POSITION1")
   txtPosition2.Text = SASDGetValue(gSaSc, lngSout, "JN6_POSITION2")
   txtPosition3.Text = SASDGetValue(gSaSc, lngSout, "JN6_POSITION3")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "JN6_CREATE_USER")
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "JN6_UPDATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN6_CREATE_DATETIME"))
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JN6_UPDATE_DATETIME"))
   
   '---- Output Detail
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   If lngRowCount = 0 Then GoTo BEFORE_EXIT
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_JN5_D_ID, "JN5_D_ID")
      
      Select Case mProductType
         Case PRODUCT_TYPE_OFFICE
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
            Call .SetValue(GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
            Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
            Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
            Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
            Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
            Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
            Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
            
         Case PRODUCT_TYPE_SURVEY
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "SURVEY_TYPE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "SURVEY_TYPE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "SURVEY_TYPE_NAME")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_SURVEY_ID")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_SURVEY_CODE")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_SURVEY_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_ID, "SURVEY_ID")
            Call .SetValue(GCOL.C_OFF_EQ_NO, "SURVEY_NO")
            Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "PROPERTY_DESC")
            Call .SetValue(GCOL.C_OFF_EQ_MODEL, "MODEL_DESC")
            Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "SERIAL_NO")
            Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
            Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
            Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "MAKE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "MAKE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "MAKE_NAME")
      End Select
      
      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_FLAG_DISPOSAL, "FLAG_DISPOSAL")
      Call .SetValue(GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
      Call .SetValue(GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
      Call .SetValue(GCOL.C_OPINION_REMARK, "OPINION_REMARK")
      Call .SetValue(GCOL.C_FLAG_APPROVE_D, "FLAG_APPROVE_D")
      
      For lngI = 1 To lngRowCount
         pData(GCOL.C_ORDER_NO) = lngI
      
         pData(GCOL.C_JN5_D_ID) = .GetValue(GCOL.C_JN5_D_ID)
         pData(GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(GCOL.C_OFF_EQ_TYPE_ID)
         pData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
         pData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
         pData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
         pData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
         pData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
         pData(GCOL.C_OFF_EQ_ID) = .GetValue(GCOL.C_OFF_EQ_ID)
         pData(GCOL.C_OFF_EQ_NO) = .GetValue(GCOL.C_OFF_EQ_NO)
         pData(GCOL.C_OFF_EQ_PROPERTY) = .GetValue(GCOL.C_OFF_EQ_PROPERTY)
         pData(GCOL.C_OFF_EQ_MODEL) = .GetValue(GCOL.C_OFF_EQ_MODEL)
         pData(GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(GCOL.C_OFF_EQ_SERIAL_NO)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(GCOL.C_OFF_EQ_MAKE_ID)
         pData(GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
         pData(GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(GCOL.C_OFF_EQ_MAKE_NAME)
         pData(GCOL.C_UNIT_PRICE) = .GetValue(GCOL.C_UNIT_PRICE)
         pData(GCOL.C_QUANTITY) = .GetValue(GCOL.C_QUANTITY)
         pData(GCOL.C_FLAG_DISPOSAL) = .GetValue(GCOL.C_FLAG_DISPOSAL)
         pData(GCOL.C_LAST_SALES_PRICE) = .GetValue(GCOL.C_LAST_SALES_PRICE)
         pData(GCOL.C_CURRENT_PRICE) = .GetValue(GCOL.C_CURRENT_PRICE)
         pData(GCOL.C_OPINION_REMARK) = .GetValue(GCOL.C_OPINION_REMARK)
         pData(GCOL.C_FLAG_APPROVE_D) = .GetValue(GCOL.C_FLAG_APPROVE_D)
         
         pData(GCOL.C_LAST_SALES_PRICE_OLD) = pData(GCOL.C_LAST_SALES_PRICE)
         
         mCArray.Add pData

      Next lngI

   End With
   
   Call SetDispGridValue
   Call mCGridEx.Rebind
   
   LoadData = True
   
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AddCommonVars(gSaSc As SASc_5, lngSin As Long) As Boolean
   On Error GoTo ErrHandle
   Dim in_Org_ID As String
   Dim in_JN5_ID As String
   Dim in_JN6_DOC_DATE As String
   
   AddCommonVars = False
   
   '--- Precondition & Collect Data
   in_JN5_ID = mJN5_ID
   in_Org_ID = gUser.ORG_ID
   in_JN6_DOC_DATE = DateDMY2YMD(Trim$(MskDate(CONST_JN6_DOC_DATE).Text))
   
   '---
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", in_JN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "JN6_DOC_DATE", in_JN6_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   '--- Detail
   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", CStr(mCArray.ItemCount)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVarPipe(gSaSc, lngSin, "JN5_D_ID", mCArray, GCOL.C_JN5_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "OFF_EQ_ID", mCArray, GCOL.C_OFF_EQ_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "CURRENT_PRICE", mCArray, GCOL.C_CURRENT_PRICE) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "LAST_SALES_PRICE", mCArray, GCOL.C_LAST_SALES_PRICE) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVarPipe(gSaSc, lngSin, "FLAG_DISPOSAL", mCArray, GCOL.C_FLAG_DISPOSAL) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "OPINION_REMARK", mCArray, GCOL.C_OPINION_REMARK) Then GoTo BEFORE_EXIT
   
   AddCommonVars = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCommonVars")
   Err.Raise gErrhandler.LastErrNo, "AddCommonVars", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   UpdateData = False
   
   mServiceName = "E13_UpdJN6"

   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", CONST_SV_OPT_UPDATE) Then GoTo BEFORE_EXIT
   
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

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
   Dim mServiceName As String
   
   Dim sOrgId As String: sOrgId = gUser.ORG_ID
   
   DeleteData = False

   mServiceName = "E13_UpdJN6"

   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", CONST_SV_OPT_DELETE) Then GoTo BEFORE_EXIT
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

'---------------------------------------------------------
' END OF CALL SERVICE FUNCTIONS
'---------------------------------------------------------

Private Sub ClearDetail()
   On Error GoTo ErrHandle

   txtTypeCode.Text = ""
   txtTypeName.Text = ""
   
   txtOffEqCode.Text = ""
   txtOffEqName.Text = ""
   txtOffEqNo.Text = ""
   
   txtQuantity.Text = ""
   
   txtPrice.Text = ""
   txtUnitName.Text = ""
   
   txtCurrentPrice.Text = ""
   txtLastSalePrice.Text = ""
   txtOpinionRemark.Text = ""
   
   cboReason.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If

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
      mJN5_DocDate = ""
   End If

   If bClearDocNo Then
      txtDocNo.Text = ""
   End If

   mJN5_DocNo = ""
   txtBudgetYear.Text = ""
   
   lblStatus.Caption = ""
   
   MskDate(CONST_JN6_EST_DATE).Text = gConstMskDate
   MskDate(CONST_JN6_DOC_DATE).Text = gConstMskDate
   
   cboCommitee1.Text = ""
   cboCommitee2.Text = ""
   cboCommitee3.Text = ""
   
   txtPosition1.Text = ""
   txtPosition2.Text = ""
   txtPosition3.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

   Call ClearGrid
   Call ClearDetail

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
      lblType.Caption = Replace(LBL_TYPE, KEY_PRODUCT_TYPE, PRODUCT_TYPE_SURVEY_DESC)
      lblAsset.Caption = Replace(LBL_ASSET, KEY_PRODUCT_TYPE, PRODUCT_TYPE_SURVEY_DESC)
      mGrdAssetName = Replace(GRD_ASSET_NAME, KEY_PRODUCT_TYPE, PRODUCT_TYPE_SURVEY_DESC)
   Else
      mScreenID = SCREEN_ID_OFFICE
      mTitleName = Replace(TITLE_NAME, KEY_PRODUCT_TYPE, PRODUCT_TYPE_OFFICE_DESC)
      lblType.Caption = Replace(LBL_TYPE, KEY_PRODUCT_TYPE, PRODUCT_TYPE_OFFICE_DESC)
      lblAsset.Caption = Replace(LBL_ASSET, KEY_PRODUCT_TYPE, PRODUCT_TYPE_OFFICE_DESC)
      mGrdAssetName = Replace(GRD_ASSET_NAME, KEY_PRODUCT_TYPE, PRODUCT_TYPE_OFFICE_DESC)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitScreenInfo")
   Err.Raise gErrhandler.LastErrNo, "InitScreenInfo", gErrhandler.LastErrMsg
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   
   Me.tag = mObjectCode
   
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

Private Sub FillDetailData()
   On Error GoTo ErrHandle
   
   Dim lngRow As Long
   Dim bApproved As Boolean
   Dim bEditMode As Boolean: bEditMode = IIf(iMode = Enum_ScrMode.Edit, True, False)
   
   If mCArray.ItemCount = 0 Then
      Call ClearDetail
      Call Caption_Approve
      GoTo BEFORE_EXIT
   End If
   
   lngRow = grdData.RowIndex(grdData.Row)
   
   Call Caption_Approve(lngRow)
      
   txtOffEqCode.Text = Trim$(mCArray(lngRow, GCOL.C_ASSET_OFF_EQ_CODE))
   txtOffEqName.Text = Trim$(mCArray(lngRow, GCOL.C_ASSET_OFF_EQ_NAME))
   txtTypeCode.Text = Trim$(mCArray(lngRow, GCOL.C_OFF_EQ_TYPE_CODE))
   txtTypeName.Text = Trim$(mCArray(lngRow, GCOL.C_OFF_EQ_TYPE_NAME))
   
   txtOffEqNo.Text = Trim$(mCArray(lngRow, GCOL.C_OFF_EQ_NO))
      
   txtQuantity.Text = Format_Number(Trim$(mCArray(lngRow, GCOL.C_QUANTITY)), 0, True)
   txtUnitName.Text = Trim$(mCArray(lngRow, GCOL.C_UNIT_SHORT_NAME))
   txtPrice.Text = Format_Number(Trim$(mCArray(lngRow, GCOL.C_UNIT_PRICE)), 2, True)
   txtCurrentPrice.Text = Format_Number(Trim$(mCArray(lngRow, GCOL.C_CURRENT_PRICE)), 2, True)
   txtLastSalePrice.Text = Format_Number(Trim$(mCArray(lngRow, GCOL.C_LAST_SALES_PRICE)), 2, True)
   txtOpinionRemark.Text = Trim$(mCArray(lngRow, GCOL.C_OPINION_REMARK))
   
   bApproved = IIf(Trim$(mCArray(lngRow, GCOL.C_FLAG_APPROVE_D)) = FLAG_Y, True, False)
   
   If Trim$(mCArray(lngRow, GCOL.C_FLAG_DISPOSAL)) = FLAG_Y Then
      cboReason.listindex = 0
      Call SetDetailEditable(bEditMode And (Not bApproved))
      
   ElseIf Trim$(mCArray(lngRow, GCOL.C_FLAG_DISPOSAL)) = FLAG_N Then
      cboReason.listindex = 1
      Call SetDetailEditable(bEditMode And (Not bApproved))
      
   Else
      cboReason.listindex = 2
      Call SetDetailEditable(False)
      txtCurrentPrice.Text = ""
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetailData")
   Err.Raise gErrhandler.LastErrNo, "FillDetailData", gErrhandler.LastErrMsg
End Sub

Private Sub InitCombo()
   On Error GoTo ErrHandle

   cboReason.Clear
   cboReason.AddItem "ควรจำหน่าย" ' index = 0
   cboReason.AddItem "ควรระงับ" ' index = 1
   cboReason.AddItem "" ' index = 2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCombo")
   Err.Raise gErrhandler.LastErrNo, "InitCombo", gErrhandler.LastErrMsg
End Sub

Private Sub InitFormatStyles()
   On Error GoTo ErrHandle
   Dim fscustom As JSFormatStyle

   Set fscustom = grdData.FormatStyles.Add("Cancel")
   'fscustom.ForeColor = vbRed ' -- Red ?
   fscustom.BackColor = &HE2D9BA
   
   Set fscustom = grdData.FormatStyles.Add("Normal")
   fscustom.ForeColor = vbBlack
   fscustom.BackColor = vbWhite
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitFormatStyles")
   Err.Raise gErrhandler.LastErrNo, "InitFormatStyles", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim colNew As JSColumn
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ชื่อประเภทครุภัณฑ์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, mGrdAssetName, 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมายเลขครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft, jgexNoButton)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ราคาซื้อหรือได้มา", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ควรจำหน่าย/ระงับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็น", 4, jgexAlignLeft)

   m_TotalWidth = 16

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   mCGridEx.NotOverideRowFormat = True
   
   With grdData.Columns
      .Item(1).Width = 690
      .Item(2).Width = 1530
      .Item(3).Width = 1515
      .Item(4).Width = 3240
      .Item(5).Width = 2745
      .Item(6).Width = 810
      .Item(7).Width = 1185
      .Item(8).Width = 1335
      .Item(9).Width = 1665
      .Item(10).Width = 2175
      .Item(11).Width = 1410
      .Item(12).Width = 3000
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

'---------------------------------------------------------
' CALL SERVICE FUNCTIONS
'---------------------------------------------------------

Private Sub SetDispGridValue(Optional ByVal iRow As Integer = -1)
   On Error GoTo ErrHandle
   Dim pData() As Variant
   
   Dim iRowIndex As Long
   Dim iRowStart As Long
   Dim iRowEnd As Long

   If iRow <> -1 Then
      iRowStart = iRow
      iRowEnd = iRow
   Else
      iRowStart = 1
      iRowEnd = mCArray.ItemCount
   End If
   
   For iRowIndex = iRowStart To iRowEnd
      pData = mCArray.RowData(iRowIndex)
   
      '--- For Display ---
      mCArray(iRowIndex, GCOL.C_QUANTITY_D) = Format_Number(pData(GCOL.C_QUANTITY), 0)
      mCArray(iRowIndex, GCOL.C_UNIT_PRICE_D) = Format_Number(pData(GCOL.C_UNIT_PRICE))
      mCArray(iRowIndex, GCOL.C_CURRENT_PRICE_D) = Format_Number(pData(GCOL.C_CURRENT_PRICE))
      mCArray(iRowIndex, GCOL.C_LAST_SALES_PRICE_D) = Format_Number(pData(GCOL.C_LAST_SALES_PRICE))
      
      If pData(GCOL.C_FLAG_DISPOSAL) = FLAG_Y Then
         mCArray(iRowIndex, GCOL.C_FLAG_DISPOSAL_D) = gConstFLAG_OFFICER_DISPOSAL_Y
      ElseIf pData(GCOL.C_FLAG_DISPOSAL) = FLAG_N Then
         mCArray(iRowIndex, GCOL.C_FLAG_DISPOSAL_D) = gConstFLAG_OFFICER_DISPOSAL_N
      Else
         mCArray(iRowIndex, GCOL.C_FLAG_DISPOSAL_D) = ""
      End If
      
   Next iRowIndex

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDispGridValue")
   Err.Raise gErrhandler.LastErrNo, "SetDispGridValue", gErrhandler.LastErrMsg
End Sub

Private Sub SaveDetail()
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim pData(GCOL.C_COUNT - 1) As String
   
   iRow = grdData.RowIndex(grdData.Row)

   pData(GCOL.C_CURRENT_PRICE) = Format_Number(Trim$(txtCurrentPrice.Text), 2, True)
   pData(GCOL.C_LAST_SALES_PRICE) = Format_Number(Trim$(txtLastSalePrice.Text), 2, True)
   pData(GCOL.C_OPINION_REMARK) = Trim$(txtOpinionRemark.Text)

   If cboReason.listindex = 0 Then
      pData(GCOL.C_FLAG_DISPOSAL) = FLAG_Y
      pData(GCOL.C_FLAG_DISPOSAL_D) = gConstFLAG_OFFICER_DISPOSAL_Y
   ElseIf cboReason.listindex = 1 Then
      pData(GCOL.C_FLAG_DISPOSAL) = FLAG_N
      pData(GCOL.C_FLAG_DISPOSAL_D) = gConstFLAG_OFFICER_DISPOSAL_N
   Else
      pData(GCOL.C_FLAG_DISPOSAL) = ""
      pData(GCOL.C_FLAG_DISPOSAL_D) = ""
      
      pData(GCOL.C_CURRENT_PRICE) = ""
      pData(GCOL.C_LAST_SALES_PRICE) = ""
      pData(GCOL.C_OPINION_REMARK) = ""
   End If

   mCArray.data(iRow, GCOL.C_CURRENT_PRICE) = UnFormat_Number(pData(GCOL.C_CURRENT_PRICE))
   mCArray.data(iRow, GCOL.C_LAST_SALES_PRICE) = UnFormat_Number(pData(GCOL.C_LAST_SALES_PRICE))
   mCArray.data(iRow, GCOL.C_OPINION_REMARK) = pData(GCOL.C_OPINION_REMARK)
   mCArray.data(iRow, GCOL.C_FLAG_DISPOSAL) = pData(GCOL.C_FLAG_DISPOSAL)
   mCArray.data(iRow, GCOL.C_FLAG_DISPOSAL_D) = pData(GCOL.C_FLAG_DISPOSAL_D)
   
   '--- For Display
   
   Call SetDispGridValue(iRow)
   Call mCGridEx.RefreshRowIndex(iRow)
   
   grdData.Row = iRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveDetail")
   Err.Raise gErrhandler.LastErrNo, "SaveDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailEditable(bEnabled As Boolean)
   On Error GoTo ErrHandle
   
   If cboReason.listindex = 2 Then bEnabled = False

   txtCurrentPrice.Locked = Not bEnabled
   txtLastSalePrice.Locked = Not bEnabled
   
   txtOpinionRemark.Locked = Not bEnabled

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailEditable")
   Err.Raise gErrhandler.LastErrNo, "SetDetailEditable", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(enScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle

   Select Case enScrMode

      Case Enum_ScrMode.Initial
         cmdSaveDetail.enabled = False
         cboReason.enabled = False

         Call SetDetailEditable(False)

      Case Enum_ScrMode.Ready
         cmdSaveDetail.enabled = True
         cboReason.enabled = True

         Call SetDetailEditable(Not cboReason.listindex = 2)

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Function SetLocalMode(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle

   Select Case enScrMode
      
      Case Enum_ScrMode.Initial, Enum_ScrMode.Ready
         If enScrMode = Initial Then
            grdData.enabled = False
         Else
            grdData.enabled = True
         End If
         
         'Top Screen ------
         txtDocNo.Locked = False
         cmdFind.enabled = cBoolTag(cmdFind.tag)
      
         'Bottom Screen -----
         cboCommitee1.enabled = False
         cboCommitee2.enabled = False
         cboCommitee3.enabled = False
         
         txtPosition1.Locked = True
         txtPosition2.Locked = True
         txtPosition3.Locked = True
         
         MskDate(CONST_JN6_EST_DATE).enabled = False
         cmdCalen(CONST_JN6_EST_DATE).enabled = False
         
         MskDate(CONST_JN6_DOC_DATE).enabled = False
         cmdCalen(CONST_JN6_DOC_DATE).enabled = False

      Case Enum_ScrMode.Edit
         grdData.enabled = True
         
         'Top Screen ------
         txtDocNo.Locked = True
         cmdFind.enabled = False
         
         'Bottom Screen -----
         MskDate(CONST_JN6_DOC_DATE).enabled = True
         cmdCalen(CONST_JN6_DOC_DATE).enabled = True
         
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpJN5()
   On Error GoTo ErrHandle
   Dim sSearchOption As String
   Dim sServiceOption As String
   Dim frmSearch As frmEMSSD01s
   
   sSearchOption = "A" ' แต่งตั้งคณะกรรมการแล้ว
   sServiceOption = CONST_SERVICE_OPT_GET_SHOW
   
   Set frmSearch = New frmEMSSD01s
   
   frmSearch.gSearchOption = sSearchOption
   frmSearch.PRODUCT_TYPE = mProductType
   frmSearch.show vbModal
   
   If Not frmSearch.gDialogResult = vbOK Then GoTo BEFORE_EXIT
   
   mJN5_ID = frmSearch.JN5_ID
   
   If Not LoadData() Then GoTo BEFORE_EXIT

   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   Call FillDetailData
   
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If
   
BEFORE_EXIT:
   Unload frmSearch
   If Not frmSearch Is Nothing Then Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Unload frmSearch
   If Not frmSearch Is Nothing Then Set frmSearch = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopupJN5")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   Dim sTempDate1 As String
   Dim sTempDate2 As String
   Set cls = New clsValidateCboOfficer
   
   Validate_Master = False
   
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   
   If Not Validate_GridData Then
      mLock.UnlockUI
      If grdData.enabled Then grdData.SetFocus
      GoTo BEFORE_EXIT
   End If

   'Already not editable -- Just in case
   If MskDate(CONST_JN6_EST_DATE).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่แต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      MskDate(CONST_JN6_EST_DATE).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date(MskDate(CONST_JN6_EST_DATE).Text, True, , "วันที่แต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง", , False) Then
         mLock.UnlockUI
         MskDate(CONST_JN6_EST_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   '------------------------------------

   If Not Validate_Date(MskDate(CONST_JN6_DOC_DATE).Text, True, , "วันที่จัดทำ", , True) Then
      mLock.UnlockUI
      If MskDate(CONST_JN6_DOC_DATE).Visible And MskDate(CONST_JN6_DOC_DATE).enabled Then
         MskDate(CONST_JN6_DOC_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Not Validate_Date_InBudgetYear(MskDate(CONST_JN6_DOC_DATE).Text, txtBudgetYear.Text) Then
      mLock.UnlockUI
      If MskDate(CONST_JN6_DOC_DATE).Visible And MskDate(CONST_JN6_DOC_DATE).enabled Then
         MskDate(CONST_JN6_DOC_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
  
   If Trim$(cboCommitee1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboCommitee1.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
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

   If Trim$(cboCommitee2.Text) = Trim$(cboCommitee3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboCommitee3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPosition3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If mJN5_DocDate <> "" Then
      sTempDate1 = DateDMY2YMD(MskDate(CONST_JN6_DOC_DATE).Text)
      sTempDate1 = Replace(sTempDate1, "-", "")

      sTempDate2 = DateDMY2YMD(mJN5_DocDate)
      sTempDate2 = Replace(sTempDate2, "-", "")

      If val(sTempDate2) > val(sTempDate1) Then
         Call GetResMsg(0, "วันที่จัดทำ จน.6 ต้องไม่น้อยกว่าวันที่จัดทำ จน.5 (" & mJN5_DocDate & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(CONST_JN6_DOC_DATE).enabled Then MskDate(CONST_JN6_DOC_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   Call cls.AddCombo(cboCommitee1)
   Call cls.AddCombo(cboCommitee2)
   Call cls.AddCombo(cboCommitee3)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   Validate_Master = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
   On Error GoTo ErrHandle
   
   Validate_Detail = False

   If cboReason.Text = "" Or cboReason.listindex = 2 Then
      Call GetResMsg(0, "กรุณาเลือกความเห็นคณะกรรมการฯ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboReason.enabled Then cboReason.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboReason.listindex <> 2 Then
   
      If Trim$(txtLastSalePrice.Text) <> "" Then
         If Not CheckNumberFloating(UnFormat_Number(txtLastSalePrice.Text), gConstFormat_16Digit) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาขายทอดตลาดครั้งสุดท้าย", " [ตัวเลขทศนิยม 14, 2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtLastSalePrice.enabled Then txtLastSalePrice.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   
      If Trim$(txtCurrentPrice.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ราคาที่เหลือในปัจจุบัน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtCurrentPrice.enabled Then txtCurrentPrice.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not CheckNumberFloating(txtCurrentPrice.Text, gConstFormat_16Digit) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่เหลือในปัจจุบัน", " [ตัวเลขทศนิยม 14, 2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtCurrentPrice.enabled Then txtCurrentPrice.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      
   End If

   Validate_Detail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Function Validate_GridData() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim sPartCode As String
   Dim iCount As Long
   Validate_GridData = False

   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdData.enabled Then grdData.SetFocus
      GoTo BEFORE_EXIT
   End If

   For i = 1 To mCArray.ItemCount
      If Trim$(mCArray.data(i, GCOL.C_FLAG_DISPOSAL)) = "" Then
         iCount = iCount + 1
      End If
   Next

   If iCount = mCArray.ItemCount Then ' check ว่าต้องทำ จน 6 อย่างน้อย 1 รายการ
      Call GetResMsg(0, "กรุณากรอกข้อมูลความเห็นคณะกรรมการ อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboReason.enabled Then cboReason.SetFocus
      GoTo BEFORE_EXIT
   End If

   Validate_GridData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_GridData")
   Err.Raise gErrhandler.LastErrNo, "Validate_GridData", gErrhandler.LastErrMsg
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

Private Sub Caption_Approve(Optional ByVal iRow As Long)
   On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      If Trim$(mCArray.data(iRow, GCOL.C_FLAG_APPROVE_D)) = FLAG_Y Then
         lblStatus.Caption = "****** อนุมัติแล้ว ******"
      Else
         lblStatus.Caption = ""
      End If
   Else
      lblStatus.Caption = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Caption_Approve")
   Err.Raise gErrhandler.LastErrNo, "Caption_Approve", gErrhandler.LastErrMsg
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
   
   Call InitScreenInfo
   
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, False)
   Call InitGrid
   Call InitFormatStyles
   Call InitCombo
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   fraDetail.BackColor = COLOR_TAB_PANEL
   
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   
   lblStatus.Caption = "" ' Clear Status Caption
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   cboCommitee1.Clone = gCboOfficer
   cboCommitee2.Clone = gCboOfficer
   cboCommitee3.Clone = gCboOfficer
   cboCommitee1.LockLevel = cbsOffice
   cboCommitee2.LockLevel = cbsOffice
   cboCommitee3.LockLevel = cbsOffice
         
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
   If Not frmEMSSD03 Is Nothing Then Set frmEMSSD03 = Nothing
   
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
   txtPosition1.Text = cboCommitee1.Text2
End Sub

Private Sub cboCommitee1_Click()
   txtPosition1.Text = cboCommitee1.Text2
End Sub

Private Sub cboCommitee2_Change()
   txtPosition2.Text = cboCommitee2.Text2
End Sub

Private Sub cboCommitee2_Click()
   txtPosition2.Text = cboCommitee2.Text2
End Sub

Private Sub cboCommitee3_Change()
   txtPosition3.Text = cboCommitee3.Text2
End Sub

Private Sub cboCommitee3_Click()
   txtPosition3.Text = cboCommitee3.Text2
End Sub

Private Sub cboReason_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim iRow As Long: iRow = grdData.RowIndex(grdData.Row)
   
   Call SetDetailEditable(Not cboReason.listindex = 2)
   If cboReason.listindex = 2 Then
      txtCurrentPrice.Text = ""
      txtLastSalePrice.Text = mCArray(iRow, GCOL.C_LAST_SALES_PRICE_OLD)
      txtOpinionRemark.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReason_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(MskDate(Index))
   mLock.UnlockUI
   If MskDate(Index).Visible And MskDate(Index).enabled Then
      MskDate(Index).SetFocus
   End If
   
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

   Call ClearScreen(False, True)
   
   If iMode = Add Then
      '--- Just In Case
      iMode = Initial
      
   ElseIf iMode = Edit Then
   
      iMode = Ready
      If Not LoadData Then GoTo BEFORE_EXIT
      
   End If
   
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   Call FillDetailData

   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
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

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim sDocNo As String
   Dim errcode As Long
   
   If MskDate(CONST_JN6_DOC_DATE).Text = gConstMskDate Then
      Call GetResMsg(0, "ไม่สามารถลบได้ เนื่องจาก อ้างถึงเลขที่บันทึก จน.5 ยังไม่ได้ทำ จน.6", , vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, mTitleName), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearScreen(True, True) ' -- Complete Clear
   
   iMode = Initial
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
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
   
'   Dim i As Integer
'   For i = 1 To grdData.Columns.count
'      Debug.Print ".Item(" & i & ").Width = " & grdData.Columns(i).Width
'   Next i

   iMode = Edit
   dMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   Call FillDetailData
   
   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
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
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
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
      Dim sDateTime As String, sDocDate As String
      Dim sOrg_name As String
   
      If Trim$(MskDate(CONST_JN6_DOC_DATE).Text) = gConstMskDate Then
         Call GetResMsg(0, "ไม่สามารถพิมพ์ได้เนื่องจากยังไม่ได้ทำ จน.6", , vbInformation, MSG_TITLE_INFORMATION)
         GoTo BEFORE_EXIT
      End If
   
      sDateTime = GetServerUserDate
   
      sOrg_name = "ศูนย์เครื่องจักรกล " & gUser.Org_Name & " " & gUser.Parent_Org_Name
      sOrg_name = sOrg_name & " รหัส " & gUser.Org_Code & "-" & gUser.Org_SubCode
   
      Set mClsReport = New ClsRptEMSFD03
      '************** load form preview *******************
      Load frmPreview
      Set mClsReport.CGridArray = mCArray
      Set mClsReport.VSPrinter = frmPreview.mSVSP
   
      Call mClsReport.AddParam(sDateTime, "DATETIME")
      Call mClsReport.AddParam(sOrg_name, "ORG_NAME")
      Call mClsReport.AddParam(Trim$(txtDocNo.Text), "DOC_NO")
      If Trim$(MskDate(CONST_JN6_DOC_DATE).Text) = gConstMskDate Then sDocDate = "" Else sDocDate = MskDate(CONST_JN6_DOC_DATE).Text
      Call mClsReport.AddParam(sDocDate, "DOC_DATE")
      
   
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

Private Sub cmdSaveDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
   Call SaveDetail
   
   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdDetailSave_Click")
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
   If Not UpdateData Then GoTo BEFORE_EXIT
   
   Call ClearScreen(False, True)
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   Call FillDetailData
   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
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

Private Sub grdData_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call FillDetailData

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

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call FillDetailData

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

Private Sub grdData_RowFormat(RowBuffer As GridEX20.JSRowData)
   On Error GoTo ErrHandle

   If Trim$(mCArray.data(RowBuffer.RowIndex, GCOL.C_FLAG_APPROVE_D)) = FLAG_Y Then
      RowBuffer.RowStyle = "Cancel"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowFormat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCurrentPrice_GotFocus()
   On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtCurrentPrice, 2, False)
   Call SetHighLightTextBox(txtCurrentPrice)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCurrentPrice_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCurrentPrice_LostFocus()
   On Error GoTo ErrHandle

   Call SetReplaceFormatNumberTextBox(txtCurrentPrice, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCurrentPrice_LostFocus")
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

   If iMode = Add Or iMode = Edit Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   Call ClearScreen(True)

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

   Dim sCode As String
   Dim errcode As Long

   'iMode = Add # Just in case
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   If iMode = Initial Then
      mJN5_DocNo = Trim$(txtDocNo.Text)
   End If
   
   If Not KeyCode = vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   Call FillDetailData
   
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

