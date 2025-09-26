VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS231 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7425
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11895
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7425
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   5520
      TabIndex        =   75
      Top             =   6720
      Width           =   2025
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   16
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6780
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.CheckBox chkType 
         BackColor       =   &H00FFFFFF&
         Caption         =   "หักกลบลบหนี้"
         Height          =   255
         Left            =   420
         TabIndex        =   53
         Top             =   570
         Width           =   1365
      End
      Begin VB.CommandButton cmdDate 
         Enabled         =   0   'False
         Height          =   320
         Left            =   6675
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   540
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   320
         Left            =   3240
         TabIndex        =   36
         Top             =   180
         Width           =   375
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Height          =   5415
         Left            =   90
         TabIndex        =   10
         Top             =   870
         Width           =   11550
         Begin EMS.SmartTextBox txtMapVAT 
            Height          =   315
            Left            =   7260
            TabIndex        =   69
            Top             =   4920
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMapS 
            Height          =   315
            Left            =   7260
            TabIndex        =   68
            Top             =   4560
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMapO 
            Height          =   315
            Left            =   7260
            TabIndex        =   67
            Top             =   4200
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMapV 
            Height          =   315
            Left            =   2280
            TabIndex        =   66
            Top             =   4920
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMapC 
            Height          =   315
            Left            =   2280
            TabIndex        =   65
            Top             =   4560
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMapW 
            Height          =   315
            Left            =   2280
            TabIndex        =   64
            Top             =   4200
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   10080
            TabIndex        =   60
            Top             =   4500
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtInvDetail 
            Height          =   315
            Left            =   2130
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   2040
            Width           =   9260
            _ExtentX        =   16325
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
         Begin EMS.SmartTextBox txtCreateInvName 
            Height          =   315
            Left            =   2130
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   960
            Width           =   4605
            _ExtentX        =   8123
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
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   10080
            TabIndex        =   33
            Top             =   4920
            Width           =   1335
         End
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   10080
            TabIndex        =   32
            Top             =   4080
            Width           =   1335
         End
         Begin VB.CommandButton cmdInvoiceNo 
            Caption         =   "..."
            Height          =   320
            Left            =   4020
            TabIndex        =   21
            Top             =   240
            Width           =   375
         End
         Begin EMS.SmartTextBox txtInvoiceNo 
            Height          =   315
            Left            =   2130
            TabIndex        =   20
            Top             =   240
            Width           =   1875
            _ExtentX        =   3307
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
         Begin GridEX20.GridEX grdData 
            Height          =   1620
            Left            =   90
            TabIndex        =   13
            Top             =   2430
            Width           =   11325
            _ExtentX        =   19976
            _ExtentY        =   2858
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
            FormatStyle(1)  =   "frmACCS231.frx":0000
            FormatStyle(2)  =   "frmACCS231.frx":015C
            FormatStyle(3)  =   "frmACCS231.frx":020C
            FormatStyle(4)  =   "frmACCS231.frx":02C0
            FormatStyle(5)  =   "frmACCS231.frx":0398
            FormatStyle(6)  =   "frmACCS231.frx":0450
            FormatStyle(7)  =   "frmACCS231.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS231.frx":0550
         End
         Begin EMS.SmartTextBox txtInvoiceDate 
            Height          =   315
            Left            =   5580
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   240
            Width           =   1155
            _ExtentX        =   2037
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
         Begin EMS.SmartTextBox txtDocDate 
            Height          =   315
            Left            =   5580
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   600
            Width           =   1155
            _ExtentX        =   2037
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   2130
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   600
            Width           =   2265
            _ExtentX        =   3995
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
         Begin EMS.SmartTextBox txtAmt 
            Height          =   315
            Left            =   9120
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   240
            Width           =   2265
            _ExtentX        =   3995
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtPayAmt 
            Height          =   315
            Left            =   9120
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   600
            Width           =   2265
            _ExtentX        =   3995
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtRenter 
            Height          =   315
            Left            =   2130
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   1320
            Width           =   4605
            _ExtentX        =   8123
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
         Begin EMS.SmartTextBox txtRemainAmt 
            Height          =   315
            Left            =   9120
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   1320
            Width           =   2265
            _ExtentX        =   3995
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtOverAmt 
            Height          =   315
            Left            =   9120
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   1680
            Width           =   2265
            _ExtentX        =   3995
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtRecoupAmt 
            Height          =   315
            Left            =   9120
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   960
            Width           =   2265
            _ExtentX        =   3995
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtDetail 
            Height          =   315
            Left            =   2130
            TabIndex        =   73
            TabStop         =   0   'False
            Top             =   1680
            Width           =   1700
            _ExtentX        =   2990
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
         Begin VB.Label lblDetail 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำเดือน / ปี"
            Height          =   195
            Left            =   150
            TabIndex        =   74
            Top             =   1740
            Width           =   1905
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ Map รหัส O"
            Height          =   195
            Left            =   5370
            TabIndex        =   72
            Top             =   4260
            Width           =   1785
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ Map รหัส S"
            Height          =   195
            Left            =   5370
            TabIndex        =   71
            Top             =   4620
            Width           =   1785
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ Map  VAT"
            Height          =   195
            Left            =   5340
            TabIndex        =   70
            Top             =   4980
            Width           =   1815
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ Map รหัส V"
            Height          =   195
            Left            =   420
            TabIndex        =   63
            Top             =   4980
            Width           =   1785
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ Map รหัส C"
            Height          =   195
            Left            =   420
            TabIndex        =   62
            Top             =   4620
            Width           =   1785
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ Map รหัส W"
            Height          =   195
            Left            =   420
            TabIndex        =   61
            Top             =   4260
            Width           =   1785
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รายละเอียดค่าเช่าที่แจ้งหนี้"
            Height          =   195
            Left            =   150
            TabIndex        =   58
            Top             =   2100
            Width           =   1905
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้บันทึกใบแจ้งหนี้ / เพิ่มหนี้"
            Height          =   195
            Left            =   120
            TabIndex        =   56
            Top             =   1020
            Width           =   1935
         End
         Begin VB.Label lblRecoupAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่หักกลบลบหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7260
            TabIndex        =   55
            Top             =   1020
            Width           =   1800
         End
         Begin VB.Label lblOverAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระเกิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7545
            TabIndex        =   50
            Top             =   1740
            Width           =   1515
         End
         Begin VB.Label lblRemainAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ค้างชำระ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7590
            TabIndex        =   49
            Top             =   1380
            Width           =   1470
         End
         Begin VB.Label lblRenter 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1695
            TabIndex        =   47
            Top             =   1380
            Width           =   360
         End
         Begin VB.Label lblPayAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินชำระ / Map แล้ว"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7125
            TabIndex        =   31
            Top             =   660
            Width           =   1935
         End
         Begin VB.Label lblAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่แจ้งหนี้/เพิ่มหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7080
            TabIndex        =   29
            Top             =   300
            Width           =   1980
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1215
            TabIndex        =   27
            Top             =   660
            Width           =   840
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4725
            TabIndex        =   25
            Top             =   660
            Width           =   795
         End
         Begin VB.Label lblInvoiceDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แจ้งหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4695
            TabIndex        =   23
            Top             =   300
            Width           =   825
         End
         Begin VB.Label lblInvoiceNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบแจ้งหนี้/เพิ่มหนี้"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   390
            TabIndex        =   19
            Top             =   300
            Width           =   1665
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   375
         Left            =   120
         TabIndex        =   1
         Top             =   6330
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   0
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
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   0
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
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   0
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   9
            Top             =   0
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   8
            Top             =   0
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Index           =   1
            Left            =   2790
            TabIndex        =   7
            Top             =   0
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Index           =   0
            Left            =   135
            TabIndex        =   6
            Top             =   0
            Width           =   435
         End
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Left            =   2520
         TabIndex        =   35
         Top             =   180
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3630
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   180
         Width           =   3420
         _ExtentX        =   6033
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   3750
         TabIndex        =   39
         Top             =   540
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         Alignment       =   2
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   5520
         TabIndex        =   40
         Top             =   540
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPosition 
         Height          =   315
         Left            =   8460
         TabIndex        =   42
         Top             =   540
         Width           =   3045
         _ExtentX        =   5371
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
      Begin EMS.ComboSelect cboRecorder 
         Height          =   315
         Left            =   8460
         TabIndex        =   43
         Top             =   180
         Width           =   3045
         _ExtentX        =   5371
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
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่บันทึก"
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
         Left            =   4680
         TabIndex        =   46
         Top             =   600
         Width           =   750
      End
      Begin VB.Label lblRecorderName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7650
         TabIndex        =   45
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lblPosition 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7260
         TabIndex        =   44
         Top             =   600
         Width           =   1140
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประจำปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1950
         TabIndex        =   38
         Top             =   600
         Width           =   1740
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบแจ้งหนี้/เพิ่มหนี้ของหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   180
         TabIndex        =   34
         Top             =   240
         Width           =   2250
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   18
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS231"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmACCS231"
Private Const SCREEN_ID As String = "ACCS231"
Private Const TITLE_NAME As String = "การบันทึกจับคู่ (Mapping) ใบแจ้งหนี้ค่าเช่าเข้ากับใบเสร็จรับเงิน / ใบลดหนี้"

Private Const ORG_TASK_M As String = "งานบำรุง"
Private Const ORG_TASK_OTHER As String = "งานก่อสร้าง"
Private Const ORG_TASK_M_CODE As String = "M"
Private Const REVENUE_TYPE_ID_M As String = "1"
Private Const REVENUE_TYPE_ID_OTHER As String = "2"

Private Const MAPPING_RCP As String = "I"
Private Const MAPPING_CN As String = "R"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCArray_Jr As CgrdArray
Private mLock As ClsLockUI

Private Const GET_OPTION As String = "G"
Private Const LIST_OPTION As String = "L"
Private Const COL_CHECK As Long = 0

Private mMappingID As String
Private mORG_ID As String
Private mBUDGET_YEAR As String
Private mInvID As String
Private mDccID As String
Private mOrgTask As String
Private mCreateOrgId As String
Private mRentYYYYMM As String

Private gInvoiceDate As String
Private gInvoiceNo As String
Private gDocNo As String
Private gDocDate As String
Private gAmt As String
Private gPayAmt As String
Private gMappingAmt As String
Private gRenterTag As String
Private gCreateUser As String
Private gCreateDate As String
Private gUpdateUser As String
Private gUpdateDate As String
Private gCreateInvName As String
Private mPayAmt As Double
Private mRecoupAmt As Double
Private chkClearData As Boolean

Private inv_W As Double
Private inv_C As Double
Private inv_V As Double
Private inv_O As Double
Private inv_S As Double
Private inv_VAT As Double

Private iMode As Enum_ScrMode

Private Enum COL
   C_RCP_DATE
   C_RCP_NO
   C_RCP_RENT_YM
   C_TREASURY_RCP_DATE
   C_RCP_AMT
   C_MAP_W_AMT
   C_MAP_C_AMT
   C_MAP_V_AMT
   C_MAP_O_AMT
   C_MAP_S_AMT
   C_MAP_VAT_AMT
   C_TOT_MAP_AMT
   C_RCP_ID
   C_ORG_TASK
   C_COUNT
End Enum

Private Enum COL_CN
   C_DCC_DOC_NO
   C_SK_DOC_NO
   C_SK_DOC_DATE
   C_RB_DOC_NO
   C_CN_AMT
   C_CN_W_MAP
   C_CN_C_MAP
   C_CN_V_MAP
   C_CN_O_MAP
   C_CN_S_MAP
   C_CN_VAT_MAP
   C_CN_TOT_MAP
   C_CN_DCC_ID
   C_RB_WD_ID
   C_COUNT
End Enum

Private Enum COL_JR
   C_JOURNAL_DATE
   C_ACC_NAME
   C_ACC_CODE
   C_DR_AMT
   C_CR_AMT
   C_HILIGHT_FLAG
   C_ACC_ID
   C_JOURNAL_DESCRIPTION
   C_EF_TYPE
   C_JR_ORG_ID
   C_HEADER_FLAG
   C_COUNT
End Enum
'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function EditDetail() As Boolean
On Error GoTo ErrHandle

   Dim sRCP_NO As String
   
   Dim i As Long
   Dim dbl_map_w As Double
   Dim dbl_map_c As Double
   Dim dbl_map_v As Double
   Dim dbl_map_o As Double
   Dim dbl_map_s As Double
   Dim dbl_map_vat As Double
   Dim dbl_tot_map As Double
   Dim dbl_rcp_amt As Double
   
   If Not mLock.LockUI Then Exit Function
     
   dbl_map_w = val(Unformat_Money(txtMapW.Text))
   dbl_map_c = val(Unformat_Money(txtMapC.Text))
   dbl_map_v = val(Unformat_Money(txtMapV.Text))
   dbl_map_o = val(Unformat_Money(txtMapO.Text))
   dbl_map_s = val(Unformat_Money(txtMapS.Text))
   dbl_map_vat = val(Unformat_Money(txtMapVAT.Text))
   dbl_tot_map = (dbl_map_w + dbl_map_c + dbl_map_v + dbl_map_o + dbl_map_s + dbl_map_vat)
   
   If chkType.value = Unchecked Then
      dbl_rcp_amt = mCArray(grdData.Row, COL.C_RCP_AMT)
   Else
      dbl_rcp_amt = mCArray(grdData.Row, COL_CN.C_CN_AMT)
   End If
   
   If (dbl_map_w + dbl_map_c + dbl_map_v + dbl_map_o + dbl_map_s + dbl_map_vat) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนเงินที่ต้องการ Map อย่างน้อย 1 รหัส", ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMapW.Visible And txtMapW.Enabled Then txtMapW.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_w < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ Map รหัส W ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapW.Visible And txtMapW.Enabled Then txtMapW.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_w <> 0 And inv_W = 0 Then
      MsgBox "ไม่มีการแจ้งหนี้รหัส W ฉะนั้นจึงไม่สามารถระบุจำนวนเงินที่ Map รหัส W ได้", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapW.Visible And txtMapW.Enabled Then txtMapW.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_c < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ Map รหัส C ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapC.Visible And txtMapC.Enabled Then txtMapC.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_c <> 0 And inv_C = 0 Then
      MsgBox "ไม่มีการแจ้งหนี้รหัส C ฉะนั้นจึงไม่สามารถระบุจำนวนเงินที่ Map รหัส C ได้", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapC.Visible And txtMapC.Enabled Then txtMapC.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_v < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ Map รหัส V ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapV.Visible And txtMapV.Enabled Then txtMapV.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_v <> 0 And inv_V = 0 Then
      MsgBox "ไม่มีการแจ้งหนี้รหัส V ฉะนั้นจึงไม่สามารถระบุจำนวนเงินที่ Map รหัส V ได้", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapV.Visible And txtMapV.Enabled Then txtMapV.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_o < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ Map รหัส O ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapO.Visible And txtMapO.Enabled Then txtMapO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_o <> 0 And inv_O = 0 Then
      MsgBox "ไม่มีการแจ้งหนี้รหัส O ฉะนั้นจึงไม่สามารถระบุจำนวนเงินที่ Map รหัส O ได้", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapO.Visible And txtMapO.Enabled Then txtMapO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_s < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ Map รหัส S ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapS.Visible And txtMapS.Enabled Then txtMapS.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_s <> 0 And inv_S = 0 Then
      MsgBox "ไม่มีการแจ้งหนี้รหัส S ฉะนั้นจึงไม่สามารถระบุจำนวนเงินที่ Map รหัส S ได้", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapS.Visible And txtMapS.Enabled Then txtMapS.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_vat < 0 Then
      MsgBox "กรุณาใส่จำนวนเงินที่ Map VAT ให้มากกว่าหรือเท่ากับศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapVAT.Visible And txtMapVAT.Enabled Then txtMapVAT.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_map_vat <> 0 And inv_VAT = 0 Then
      MsgBox "ไม่มีการแจ้งหนี้ VAT ฉะนั้นจึงไม่สามารถระบุจำนวนเงินที่ Map VAT ได้", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtMapVAT.Visible And txtMapVAT.Enabled Then txtMapVAT.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If dbl_tot_map > dbl_rcp_amt Then
      MsgBox "จำนวนเงินที่ Map ของทุกรหัสรวมกัน ต้องไม่เกินจำนวนเงินที่สามารถ Map ได้ของใบเสร็จรับเงินแต่ละใบ", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If chkType.value = Unchecked Then
         mCArray(grdData.Row, COL.C_MAP_W_AMT) = Format_Money(str(dbl_map_w))
         mCArray(grdData.Row, COL.C_MAP_C_AMT) = Format_Money(str(dbl_map_c))
         mCArray(grdData.Row, COL.C_MAP_V_AMT) = Format_Money(str(dbl_map_v))
         mCArray(grdData.Row, COL.C_MAP_O_AMT) = Format_Money(str(dbl_map_o))
         mCArray(grdData.Row, COL.C_MAP_S_AMT) = Format_Money(str(dbl_map_s))
         mCArray(grdData.Row, COL.C_MAP_VAT_AMT) = Format_Money(str(dbl_map_vat))
         mCArray(grdData.Row, COL.C_TOT_MAP_AMT) = Format_Money(str(dbl_tot_map))
   Else
         mCArray(grdData.Row, COL_CN.C_CN_W_MAP) = Format_Money(str(dbl_map_w))
         mCArray(grdData.Row, COL_CN.C_CN_C_MAP) = Format_Money(str(dbl_map_c))
         mCArray(grdData.Row, COL_CN.C_CN_V_MAP) = Format_Money(str(dbl_map_v))
         mCArray(grdData.Row, COL_CN.C_CN_O_MAP) = Format_Money(str(dbl_map_o))
         mCArray(grdData.Row, COL_CN.C_CN_S_MAP) = Format_Money(str(dbl_map_s))
         mCArray(grdData.Row, COL_CN.C_CN_VAT_MAP) = Format_Money(str(dbl_map_vat))
         mCArray(grdData.Row, COL_CN.C_CN_TOT_MAP) = Format_Money(str(dbl_tot_map))
   End If
   
   mCGridEx.Rebind
   Call CalculatePayAmount

   EditDetail = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "EditDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub SetProperty()
On Error GoTo ErrHandle

   mskOrg.Mask = gConstOrg
   mskOrg.Enabled = False
   mskOrg.TabStop = True
   
   cmdOrg.Enabled = False
   cmdOrg.TabStop = True
   
   txtOrgName.Enabled = False
   txtOrgName.TabStop = False
   txtOrgName.alignment = vbLeftJustify
   
   txtYear.Enabled = True
   txtYear.TabStop = False
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   mskDate.Mask = gConstMskDateFormat
   mskDate.Enabled = True
   
   cmdDate.TabStop = True
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   cboRecorder.Enabled = False
   cboRecorder.TabStop = True
   
   txtPosition.Enabled = True
   txtPosition.TabStop = True
   txtPosition.alignment = vbLeftJustify
   txtPosition.InputStyle = eNormal
   txtPosition.MaxLength = 100
   txtPosition.MaxValue = 0
   
   txtInvoiceNo.Enabled = True
   txtInvoiceNo.TabStop = True
   txtInvoiceNo.alignment = vbLeftJustify
   txtInvoiceNo.InputStyle = eNormal
   txtInvoiceNo.MaxLength = 20
   txtInvoiceNo.MaxValue = 0
   
   txtDocNo.Enabled = False
   txtDocNo.TabStop = False
   txtDocNo.alignment = vbLeftJustify
   
   txtDocDate.Enabled = False
   txtDocDate.TabStop = False
   txtDocDate.alignment = vbCenter
   
   txtAmt.Enabled = False
   txtAmt.TabStop = False
   txtAmt.alignment = vbRightJustify
   
   txtInvoiceDate.Enabled = False
   txtInvoiceDate.TabStop = False
   txtInvoiceDate.alignment = vbCenter
   
   txtRemainAmt.Enabled = False
   txtRemainAmt.TabStop = False
   txtRemainAmt.alignment = vbRightJustify
   
   txtPayAmt.Enabled = False
   txtPayAmt.TabStop = False
   txtPayAmt.alignment = vbRightJustify
      
   txtRecoupAmt.Enabled = False
   txtRecoupAmt.TabStop = False
   txtRecoupAmt.alignment = vbRightJustify
      
   txtOverAmt.Enabled = False
   txtOverAmt.TabStop = False
   txtOverAmt.alignment = vbRightJustify
      
   grdData.TabStop = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   Index = Index + 1
   chkType.tabIndex = Index
   Index = Index + 1
   mskOrg.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   txtOrgName.tabIndex = Index
   Index = Index + 1
   txtYear.tabIndex = Index
   Index = Index + 1
   mskDate.tabIndex = Index
   Index = Index + 1
   cmdDate.tabIndex = Index
   Index = Index + 1
   cboRecorder.tabIndex = Index
   Index = Index + 1
   txtPosition.tabIndex = Index
   Index = Index + 1
   txtInvoiceNo.tabIndex = Index
   Index = Index + 1
   cmdInvoiceNo.tabIndex = Index
   Index = Index + 1
   txtInvoiceDate.tabIndex = Index
   Index = Index + 1
   txtRenter.tabIndex = Index
   Index = Index + 1
   txtDocNo.tabIndex = Index
   Index = Index + 1
   txtDocDate.tabIndex = Index
   Index = Index + 1
   txtAmt.tabIndex = Index
   Index = Index + 1
   txtPayAmt.tabIndex = Index
   Index = Index + 1
   txtRecoupAmt.tabIndex = Index
   Index = Index + 1
   Index = Index + 1
   txtRemainAmt.tabIndex = Index
   Index = Index + 1
   txtOverAmt.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdAddList.tabIndex = Index
   Index = Index + 1
   cmdEditList.tabIndex = Index
   Index = Index + 1
   cmdDeleteList.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"

   Call InitForm_Style(Me, False, True, True)
   
   Call DefaultOrg
   
   mskDate.Text = gConstMskDate
   
   cboRecorder.Clone = gCboOfficer
   cboRecorder.LockLevel = cbsOffice
   
   Call SetLocalMode(Initial)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub DefaultOrg()
On Error GoTo ErrHandle

   If chkClearData = False Then
      mskOrg.Text = Format_Org(gUser.org_fullcode)
      mskOrg.tag = gUser.ORG_ID
      txtOrgName.Text = gUser.org_name
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultOrg")
   err.Raise gErrhandler.LastErrNo, "DefaultOrg", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid(Optional pMappingType As String = MAPPING_RCP)
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition

Set mCGridEx = New CGridEX

Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   If pMappingType = MAPPING_RCP Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จฯ", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จฯ", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดือน / ปี", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เงินเข้าคลัง", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่สามารถ Map ได้", 5, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส W", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส C", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส V", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส O", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส S", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map  VAT", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมชำระ", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงใบเสร็จ", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงาน", 0, jgexAlignRight, , , False)
            
      Call mCArray.Init(COL.C_COUNT)
      m_TotalWidth = 19
      
   ElseIf pMappingType = MAPPING_CN Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบลดหนี้ค่าเช่าเลขที่", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายเกินจากใบแจ้งหนี้ / เพิ่มหนี้เลขที่", 7, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่สามารถ Map ได้", 5, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส W", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส C", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส V", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส O", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส S", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map  VAT", 4, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมหักกลบลบหนี้", 4, jgexAlignRight)
      Call mCArray.Init(COL_CN.C_COUNT)
      m_TotalWidth = 20
   End If
   
'   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
         
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
 
   If pMappingType = MAPPING_CN Then
      Set fmtCon = grdData.FmtConditions.Add(COL_CN.C_RB_DOC_NO + 1, jgexEqual, "รวม")
   Else
      Set fmtCon = grdData.FmtConditions.Add(COL.C_RCP_NO + 1, jgexEqual, "รวม")
   End If
   
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   iMode = mode
   mskOrg.Enabled = False
   cmdOrg.Enabled = False
   
   If mskOrg.Text = Format_Org(gUser.org_fullcode) Then
      If chkType.value = vbChecked And Not gUser.IsOrgCenter Then
         cmdAdd.Visible = True
         cmdAdd.Enabled = True
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
      Else
         Call SetMode(Me, iMode)
      End If
   Else
      If chkType.value = vbChecked And gUser.IsOrgCenter Then
         Call SetMode(Me, iMode)
      Else
         cmdAdd.Visible = True
         cmdAdd.Enabled = True
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
      End If
   End If
   
   Select Case mode
      Case Initial
         txtYear.Locked = True
         mskDate.Enabled = False
         cmdDate.Enabled = False
         cboRecorder.Enabled = False
         txtPosition.Locked = True
         txtInvoiceNo.Locked = True
         cmdInvoiceNo.Enabled = False
         
         cmdAddList.Visible = False
         cmdAddList.Enabled = False
         cmdEditList.Visible = False
         cmdEditList.Enabled = False
         cmdDeleteList.Visible = False
         cmdDeleteList.Enabled = False
         
         txtMapW.Locked = True
         txtMapC.Locked = True
         txtMapV.Locked = True
         txtMapO.Locked = True
         txtMapS.Locked = True
         txtMapVAT.Locked = True
         
         chkType.Enabled = False
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case Add
         txtYear.Locked = False
         mskDate.Enabled = True
         cmdDate.Enabled = True
         cboRecorder.Enabled = True
         txtPosition.Locked = False
         txtInvoiceNo.Locked = False
         cmdInvoiceNo.Enabled = True
         
         cmdAddList.Visible = True
         cmdAddList.Enabled = True
         cmdEditList.Visible = True
         cmdEditList.Enabled = False
         cmdDeleteList.Visible = True
         cmdDeleteList.Enabled = False
         
         txtMapW.Locked = True
         txtMapC.Locked = True
         txtMapV.Locked = True
         txtMapO.Locked = True
         txtMapS.Locked = True
         txtMapVAT.Locked = True
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
         If gUser.IsOrgCenter Then
            chkType.Enabled = True
         Else
            chkType.Enabled = False
         End If
         
      Case edit
         txtYear.Locked = True
         mskDate.Enabled = True
         cmdDate.Enabled = True
         cboRecorder.Enabled = True
         txtPosition.Locked = False
         txtInvoiceNo.Locked = True
         cmdInvoiceNo.Enabled = False
         
         cmdAddList.Visible = True
         cmdAddList.Enabled = True
         cmdEditList.Visible = True
         cmdDeleteList.Visible = True
         If grdData.RowCount > 0 Then
            cmdEditList.Enabled = True
            cmdDeleteList.Enabled = True
            txtMapW.Locked = False
            txtMapC.Locked = False
            txtMapV.Locked = False
            txtMapO.Locked = False
            txtMapS.Locked = False
            txtMapVAT.Locked = False
         Else
            cmdEditList.Enabled = False
            cmdDeleteList.Enabled = False
            txtMapW.Locked = True
            txtMapC.Locked = True
            txtMapV.Locked = True
            txtMapO.Locked = True
            txtMapS.Locked = True
            txtMapVAT.Locked = True
         End If
         
         chkType.Enabled = False
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case Ready
         txtYear.Locked = True
         mskDate.Enabled = False
         cmdDate.Enabled = False
         cboRecorder.Enabled = False
         txtPosition.Locked = True
         txtInvoiceNo.Locked = True
         cmdInvoiceNo.Enabled = False
         
         cmdAddList.Visible = False
         cmdAddList.Enabled = False
         cmdEditList.Visible = False
         cmdEditList.Enabled = False
         cmdDeleteList.Visible = False
         cmdDeleteList.Enabled = False
         
         txtMapW.Locked = True
         txtMapC.Locked = True
         txtMapV.Locked = True
         txtMapO.Locked = True
         txtMapS.Locked = True
         txtMapVAT.Locked = True
         
         chkType.Enabled = False
         
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
         
  End Select
  
  Call CheckHaveDataInGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   Dim i As Long
   Dim sTotMap As Double
   
   If chkType.value = vbChecked Then
      If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption) Then
         mLock.UnlockUI
         If mskOrg.Visible And mskOrg.Enabled Then
            mskOrg.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_BudgetYear(txtYear.Text, lblYear.Caption, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Date(mskDate.Text, lblDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboRecorder.Text, lblRecorderName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If cboRecorder.Visible And cboRecorder.Enabled Then
         cboRecorder.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtPosition.Text, lblPosition.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If txtPosition.Visible And txtPosition.Enabled Then
         txtPosition.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtInvoiceNo.Text, lblInvoiceNo.Caption, 1, 20, True) Then
      mLock.UnlockUI
      If txtInvoiceNo.Visible And txtInvoiceNo.Enabled Then
         txtInvoiceNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtInvoiceDate.Text = "" Then
      If Not Call_A2_LstInvoiceForMap Then
         mLock.UnlockUI
         If txtInvoiceNo.Visible And txtInvoiceNo.Enabled Then
            txtInvoiceNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not grdData.RowCount > 0 Then
      If chkType.value = vbChecked Then
         MsgBox GetMsg(Require_Data_InGrid, "ใบลดหนี้ค่าเช่า"), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         MsgBox GetMsg(Require_Data_InGrid, "ใบเสร็จรับเงิน"), vbExclamation, MSG_TITLE_EXCLAMATION
      End If
      mLock.UnlockUI
      If cmdAddList.Visible And cmdAddList.Enabled Then
         cmdAddList.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate.Text, txtInvoiceDate.Text, lblDate.Caption, lblInvoiceDate.Caption, DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If chkType.value = vbChecked Then
'      If (CDbl(Unformat_Money(mCArray(mCArray.ItemCount, COL_CN.C_CN_AMT))) + CDbl(Unformat_Money(txtPayAmt.Text))) > CDbl(Unformat_Money(txtAmt.Text)) Then
      If CDbl(Unformat_Money(txtAmt.Text)) < (CDbl(Unformat_Money(txtPayAmt.Text)) + CDbl(Unformat_Money(txtRecoupAmt.Text))) Then
         MsgBox "จำนวนเงินรวมหักกลบลบหนี้มากกว่าจำนวนเงินที่แจ้งหนี้  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdAddList.Visible And cmdAddList.Enabled Then
            cmdAddList.SetFocus
         End If
         GoTo BEFORE_EXIT
'          If MsgBox("จำนวนเงินรวมหักกลบลบหนี้มากกว่าจำนวนเงินที่แจ้งหนี้ ต้องการบันทึกหรือไม่", vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
'            GoTo BEFORE_EXIT
'          End If
      End If
   Else
'      If (CDbl(Unformat_Money(mCArray(mCArray.ItemCount, COL.C_RCP_AMT))) + CDbl(Unformat_Money(txtRecoupAmt.Text))) > CDbl(Unformat_Money(txtAmt.Text)) Then
      If CDbl(Unformat_Money(txtAmt.Text)) < (CDbl(Unformat_Money(txtPayAmt.Text)) + CDbl(Unformat_Money(txtRecoupAmt.Text))) Then
         If MsgBox("จำนวนเงินรวมชำระมากกว่าจำนวนเงินที่แจ้งหนี้ ต้องการบันทึกหรือไม่", vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   For i = 0 To mCArray.ItemCount - 2
      If chkType.value = vbUnchecked Then
         sTotMap = val(Unformat_Money(mCArray(i + 1, COL.C_MAP_W_AMT))) + val(Unformat_Money(mCArray(i + 1, COL.C_MAP_C_AMT))) + _
                               val(Unformat_Money(mCArray(i + 1, COL.C_MAP_V_AMT))) + val(Unformat_Money(mCArray(i + 1, COL.C_MAP_O_AMT))) + _
                               val(Unformat_Money(mCArray(i + 1, COL.C_MAP_S_AMT))) + val(Unformat_Money(mCArray(i + 1, COL.C_MAP_VAT_AMT)))
      Else
         sTotMap = val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_W_MAP))) + val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_C_MAP))) + _
                               val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_V_MAP))) + val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_O_MAP))) + _
                               val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_S_MAP))) + val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_VAT_MAP)))
      End If
   Next i
   
   If sTotMap = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนเงินที่ต้องการ Map อย่างน้อย 1 รหัสงาน ของทุกรายการ", ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   Call cls.AddCombo(cboRecorder)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub CheckHaveDataInGrid()
On Error GoTo ErrHandle
   
   If grdData.RowCount > 0 Then
      cmdDeleteList.Enabled = True
      cmdEditList.Enabled = True
      txtYear.Locked = True
      txtInvoiceNo.Locked = True
      cmdInvoiceNo.Enabled = False
      mskOrg.Enabled = False
      cmdOrg.Enabled = False
      grdData.Enabled = True
      chkType.Enabled = False
      
      txtMapW.Locked = False
      txtMapC.Locked = False
      txtMapV.Locked = False
      txtMapO.Locked = False
      txtMapS.Locked = False
      txtMapVAT.Locked = False
   Else
      cmdDeleteList.Enabled = False
      cmdEditList.Enabled = False
      txtMapW.Locked = True
      txtMapC.Locked = True
      txtMapV.Locked = True
      txtMapO.Locked = True
      txtMapS.Locked = True
      txtMapVAT.Locked = True
      
      txtMapW.Text = ""
      txtMapC.Text = ""
      txtMapV.Text = ""
      txtMapO.Text = ""
      txtMapS.Text = ""
      txtMapVAT.Text = ""
         
      If iMode = Add Then
         txtYear.Locked = False
         txtInvoiceNo.Locked = False
         cmdInvoiceNo.Enabled = True
         If gUser.IsOrgCenter Then
            chkType.Enabled = True
            If chkType.value = vbChecked Then
               mskOrg.Enabled = True
               cmdOrg.Enabled = True
            Else
               mskOrg.Enabled = False
               cmdOrg.Enabled = False
            End If
         Else
            chkType.Enabled = False
            mskOrg.Enabled = False
            cmdOrg.Enabled = False
         End If
      End If
      grdData.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckHaveDataInGrid")
   err.Raise gErrhandler.LastErrNo, "CheckHaveDataInGrid", gErrhandler.LastErrMsg
End Sub

Private Sub CalculatePayAmount(Optional isGetData As Boolean = False)
On Error GoTo ErrHandle

   Dim i As Long
   Dim dblAmt As Double
   Dim map_W_Amt As Double
   Dim map_C_Amt As Double
   Dim map_V_Amt As Double
   Dim map_O_Amt As Double
   Dim map_S_Amt As Double
   Dim map_VAT_Amt As Double
   Dim map_tot_amt As Double
   Dim totalRemainAmt As Double
   Dim totCanMap As Double
   Dim pData() As String
   
   dblAmt = 0
   map_tot_amt = 0
      
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   For i = 1 To mCArray.ItemCount
      If chkType.value = vbChecked Then
         If mCArray(i, COL_CN.C_RB_DOC_NO) = "รวม" Then
            Call mCArray.Remove(i)
         Else
            dblAmt = dblAmt + val(Unformat_Money(mCArray(i, COL_CN.C_CN_AMT)))
            map_W_Amt = map_W_Amt + val(Unformat_Money(mCArray(i, COL_CN.C_CN_W_MAP)))
            map_C_Amt = map_C_Amt + val(Unformat_Money(mCArray(i, COL_CN.C_CN_C_MAP)))
            map_V_Amt = map_V_Amt + val(Unformat_Money(mCArray(i, COL_CN.C_CN_V_MAP)))
            map_O_Amt = map_O_Amt + val(Unformat_Money(mCArray(i, COL_CN.C_CN_O_MAP)))
            map_S_Amt = map_S_Amt + val(Unformat_Money(mCArray(i, COL_CN.C_CN_S_MAP)))
            map_VAT_Amt = map_VAT_Amt + val(Unformat_Money(mCArray(i, COL_CN.C_CN_VAT_MAP)))
            map_tot_amt = map_W_Amt + map_C_Amt + map_V_Amt + map_O_Amt + map_S_Amt + map_VAT_Amt
         End If
      Else
         If mCArray(i, COL.C_RCP_NO) = "รวม" Then
            Call mCArray.Remove(i)
         Else
            dblAmt = dblAmt + val(Unformat_Money(mCArray(i, COL.C_RCP_AMT)))
            map_W_Amt = map_W_Amt + val(Unformat_Money(mCArray(i, COL.C_MAP_W_AMT)))
            map_C_Amt = map_C_Amt + val(Unformat_Money(mCArray(i, COL.C_MAP_C_AMT)))
            map_V_Amt = map_V_Amt + val(Unformat_Money(mCArray(i, COL.C_MAP_V_AMT)))
            map_O_Amt = map_O_Amt + val(Unformat_Money(mCArray(i, COL.C_MAP_O_AMT)))
            map_S_Amt = map_S_Amt + val(Unformat_Money(mCArray(i, COL.C_MAP_S_AMT)))
            map_VAT_Amt = map_VAT_Amt + val(Unformat_Money(mCArray(i, COL.C_MAP_VAT_AMT)))
            map_tot_amt = map_W_Amt + map_C_Amt + map_V_Amt + map_O_Amt + map_S_Amt + map_VAT_Amt
         End If
      End If
   Next i
   
   If (dblAmt + map_tot_amt) <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If chkType.value = vbChecked Then
      ReDim pData(COL_CN.C_COUNT) As String
      pData(COL_CN.C_RB_DOC_NO) = "รวม"
      pData(COL_CN.C_CN_AMT) = Format_Money(str(dblAmt))
      pData(COL_CN.C_CN_W_MAP) = Format_Money(str(map_W_Amt))
      pData(COL_CN.C_CN_C_MAP) = Format_Money(str(map_C_Amt))
      pData(COL_CN.C_CN_V_MAP) = Format_Money(str(map_V_Amt))
      pData(COL_CN.C_CN_O_MAP) = Format_Money(str(map_O_Amt))
      pData(COL_CN.C_CN_S_MAP) = Format_Money(str(map_S_Amt))
      pData(COL_CN.C_CN_VAT_MAP) = Format_Money(str(map_VAT_Amt))
      pData(COL_CN.C_CN_TOT_MAP) = Format_Money(str(map_tot_amt))
   
     If isGetData <> True Then txtRecoupAmt.Text = Format_Money(str(map_tot_amt + mRecoupAmt))
   Else
      ReDim pData(COL.C_COUNT) As String
      pData(COL.C_RCP_NO) = "รวม"
      pData(COL.C_RCP_AMT) = Format_Money(str(dblAmt))
      pData(COL.C_MAP_W_AMT) = Format_Money(str(map_W_Amt))
      pData(COL.C_MAP_C_AMT) = Format_Money(str(map_C_Amt))
      pData(COL.C_MAP_V_AMT) = Format_Money(str(map_V_Amt))
      pData(COL.C_MAP_O_AMT) = Format_Money(str(map_O_Amt))
      pData(COL.C_MAP_S_AMT) = Format_Money(str(map_S_Amt))
      pData(COL.C_MAP_VAT_AMT) = Format_Money(str(map_VAT_Amt))
      pData(COL.C_TOT_MAP_AMT) = Format_Money(str(map_tot_amt))
      
       If isGetData <> True Then txtPayAmt.Text = Format_Money(str(map_tot_amt + val(mPayAmt)))
   End If
   
   totalRemainAmt = val(Unformat_Money(txtAmt.Text)) - val(Unformat_Money(txtPayAmt.Text)) - val(Unformat_Money(txtRecoupAmt.Text))
   
    If isGetData <> True Then
         If totalRemainAmt >= 0 Then
            txtRemainAmt.Text = Format_Money(str(totalRemainAmt))
            txtOverAmt.Text = "-"
         Else
            txtRemainAmt.Text = "-"
             txtOverAmt.Text = Format_Money(str(totalRemainAmt * -1))
        End If
   End If
   
   If map_tot_amt > dblAmt Then
      MsgBox "จำนวนเงินรวมที่ Map ของทุกรหัสรวมกัน ต้องไม่เกินจำนวนเงินรวมที่สามารถ Map ได้", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   mCArray.Add pData
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculatePayAmount")
   err.Raise gErrhandler.LastErrNo, "CalculatePayAmount", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle
   
   chkType.value = vbUnchecked
   
   Call DefaultOrg
   txtYear.Text = ""
   mskDate.Text = gConstMskDate
   cboRecorder.Text = ""
   txtPosition.Text = ""
   txtInvoiceNo.Text = ""
   txtPayAmt.Text = ""
   txtRecoupAmt.Text = ""
   txtOverAmt.Text = ""
   txtDetail.Text = ""
   
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   txtMapW.Text = ""
   txtMapC.Text = ""
   txtMapV.Text = ""
   txtMapO.Text = ""
   txtMapS.Text = ""
   txtMapVAT.Text = ""
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   
   gPayAmt = 0
   gMappingAmt = 0
   mPayAmt = 0
   mRecoupAmt = 0
   inv_W = 0
   inv_C = 0
   inv_V = 0
   inv_O = 0
   inv_S = 0
   inv_VAT = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Function Call_A2_GetMapInvoice() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData() As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim dblPayAmt
   Dim sOutRenterName As String
   Dim sMappingType As String
   Dim totPayAmt As Double
   Dim InvDetail As String
   Dim mapDate As String
   InvDetail = ""

   Call_A2_GetMapInvoice = False
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_ID", mMappingID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBUDGET_YEAR) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A2_GetMapInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   chkClearData = True
   
   mskOrg.Text = Format_Org(SASDGetValue(gSaSc, rcode, "RENT_ORG_FULLCODE"))
   mskOrg.tag = SASDGetValue(gSaSc, rcode, "RENT_ORG_ID")
   txtOrgName.Text = SASDGetValue(gSaSc, rcode, "RENT_ORG_NAME")
   txtOrgName.tag = SASDGetValue(gSaSc, rcode, "RENT_ORG_ID")
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   mapDate = ThaiDate(SASDGetValue(gSaSc, rcode, "MAPPING_DATE"))
   
   cboRecorder.Text = SASDGetValue(gSaSc, rcode, "RECORDER_NAME")
   txtPosition.Text = SASDGetValue(gSaSc, rcode, "RECORDER_POS")
   txtInvoiceNo.Text = SASDGetValue(gSaSc, rcode, "TYPE_DOC_NO")
   txtInvoiceDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "TYPE_DOC_DATE"))
   txtDocNo.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   txtDocDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   mskDate.Text = txtDocDate.Text
   txtAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "INV_AMT"))
   gPayAmt = SASDGetValue(gSaSc, rcode, "PAY_AMT")
   gMappingAmt = SASDGetValue(gSaSc, rcode, "MAPPING_AMT")
   totPayAmt = val(gPayAmt)
   
   txtPayAmt.Text = Format_Money(str(totPayAmt))
   txtRecoupAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "RECOUP_AMT"))
   txtRemainAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_AMT"))
   txtOverAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "CREDIT_AMT"))
   mInvID = SASDGetValue(gSaSc, rcode, "INV_ID")
   mDccID = SASDGetValue(gSaSc, rcode, "DCC_ID")
   txtRenter.tag = SASDGetValue(gSaSc, rcode, "RENTER_ID")
   sOutRenterName = SASDGetValue(gSaSc, rcode, "RENTER_NAME")
   txtRenter.Text = sOutRenterName
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   sMappingType = SASDGetValue(gSaSc, rcode, "MAPPING_TYPE")
   mCreateOrgId = SASDGetValue(gSaSc, rcode, "ORG_ID")
   txtCreateInvName.Text = SASDGetValue(gSaSc, rcode, "CREATE_INV_ORG_NAME")
   txtDetail.Text = SASDGetValue(gSaSc, rcode, "RENT_MONTH_NAME")
   mRentYYYYMM = SASDGetValue(gSaSc, rcode, "RENT_YYYY_MM")
   
   inv_W = val(SASDGetValue(gSaSc, rcode, "INV_W_AMT"))
   inv_C = val(SASDGetValue(gSaSc, rcode, "INV_C_AMT"))
   inv_V = val(SASDGetValue(gSaSc, rcode, "INV_V_AMT"))
   inv_O = val(SASDGetValue(gSaSc, rcode, "INV_O_AMT"))
   inv_S = val(SASDGetValue(gSaSc, rcode, "INV_S_AMT"))
   inv_VAT = val(SASDGetValue(gSaSc, rcode, "INV_VAT_AMT"))
   
   If inv_W > 0 Then
         InvDetail = "W = " & Format_Money(str(inv_W)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_W_AMT")) & ")"
   ElseIf inv_C > 0 Then
         InvDetail = "C = " & Format_Money(str(inv_C)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_C_AMT")) & ")"
   ElseIf inv_V > 0 Then
         InvDetail = "V = " & Format_Money(str(inv_V)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_V_AMT")) & ")"
   ElseIf inv_O > 0 Then
         InvDetail = "O = " & Format_Money(str(inv_O)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_O_AMT")) & ")"
   End If
     
   If inv_S > 0 Then
         If InvDetail <> "" Then InvDetail = InvDetail & ", "
         InvDetail = InvDetail & "S = " & Format_Money(str(inv_S)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_S_AMT")) & ")"
   End If
      
   If inv_VAT > 0 Then
         If InvDetail <> "" Then InvDetail = InvDetail & ", "
         InvDetail = InvDetail & "VAT = " & Format_Money(str(inv_VAT)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_VAT_AMT")) & ")"
   End If
      
   txtInvDetail.Text = InvDetail
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   
   If mCArray.ItemCount > 0 Then Call mCArray.Remove(mCArray.ItemCount)
   
   If sMappingType = MAPPING_RCP Then
      chkType.value = vbUnchecked
      Call initGrid
      
      ReDim pData(COL.C_COUNT) As String
      If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call cls.SetValue(COL.C_RCP_DATE, "RCP_DATE")
      Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
      Call cls.SetValue(COL.C_RCP_RENT_YM, "RCP_RENT_YM")
      Call cls.SetValue(COL.C_TREASURY_RCP_DATE, "TREASURY_RCP_DATE")
      Call cls.SetValue(COL.C_RCP_AMT, "RCP_AMT")
      Call cls.SetValue(COL.C_MAP_W_AMT, "MAP_W_AMT")
      Call cls.SetValue(COL.C_MAP_C_AMT, "MAP_C_AMT")
      Call cls.SetValue(COL.C_MAP_V_AMT, "MAP_V_AMT")
      Call cls.SetValue(COL.C_MAP_O_AMT, "MAP_O_AMT")
      Call cls.SetValue(COL.C_MAP_S_AMT, "MAP_S_AMT")
      Call cls.SetValue(COL.C_MAP_VAT_AMT, "MAP_VAT_AMT")
      Call cls.SetValue(COL.C_TOT_MAP_AMT, "MAP_TOT_AMT")
      Call cls.SetValue(COL.C_RCP_ID, "RCP_ID")
      Call cls.SetValue(COL.C_ORG_TASK, "ORG_TASK")
      
      For i = 1 To RowCount
         pData(COL.C_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_RCP_DATE))
         pData(COL.C_RCP_NO) = cls.GetValue(COL.C_RCP_NO)
         pData(COL.C_RCP_RENT_YM) = cls.GetValue(COL.C_RCP_RENT_YM)
         pData(COL.C_TREASURY_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_TREASURY_RCP_DATE))
         pData(COL.C_RCP_AMT) = Format_Money(cls.GetValue(COL.C_RCP_AMT))
         pData(COL.C_MAP_W_AMT) = Format_Money(cls.GetValue(COL.C_MAP_W_AMT))
         pData(COL.C_MAP_C_AMT) = Format_Money(cls.GetValue(COL.C_MAP_C_AMT))
         pData(COL.C_MAP_V_AMT) = Format_Money(cls.GetValue(COL.C_MAP_V_AMT))
         pData(COL.C_MAP_O_AMT) = Format_Money(cls.GetValue(COL.C_MAP_O_AMT))
         pData(COL.C_MAP_S_AMT) = Format_Money(cls.GetValue(COL.C_MAP_S_AMT))
         pData(COL.C_MAP_VAT_AMT) = Format_Money(cls.GetValue(COL.C_MAP_VAT_AMT))
         pData(COL.C_TOT_MAP_AMT) = Format_Money(cls.GetValue(COL.C_TOT_MAP_AMT))
         pData(COL.C_RCP_ID) = cls.GetValue(COL.C_RCP_ID)
         pData(COL.C_ORG_TASK) = cls.GetValue(COL.C_ORG_TASK)
                 
         mCArray.Add pData
      Next i
      mOrgTask = pData(COL.C_ORG_TASK)

   ElseIf sMappingType = MAPPING_CN Then
   
      chkType.value = vbChecked
      Call initGrid(MAPPING_CN)
      
      ReDim pData(COL_CN.C_COUNT) As String
      If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_CN.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call cls.SetValue(COL_CN.C_DCC_DOC_NO, "DCC_DOC_NO")
      Call cls.SetValue(COL_CN.C_SK_DOC_NO, "SK_DOC_NO")
      Call cls.SetValue(COL_CN.C_SK_DOC_DATE, "SK_DOC_DATE")
      Call cls.SetValue(COL_CN.C_RB_DOC_NO, "RB_DOC_NO")
      Call cls.SetValue(COL_CN.C_CN_AMT, "CN_AMT")
      Call cls.SetValue(COL_CN.C_CN_W_MAP, "CN_W_MAP")
      Call cls.SetValue(COL_CN.C_CN_C_MAP, "CN_C_MAP")
      Call cls.SetValue(COL_CN.C_CN_V_MAP, "CN_V_MAP")
      Call cls.SetValue(COL_CN.C_CN_O_MAP, "CN_O_MAP")
      Call cls.SetValue(COL_CN.C_CN_S_MAP, "CN_S_MAP")
      Call cls.SetValue(COL_CN.C_CN_VAT_MAP, "CN_VAT_MAP")
      Call cls.SetValue(COL_CN.C_CN_TOT_MAP, "CN_TOT_MAP")
      Call cls.SetValue(COL_CN.C_CN_DCC_ID, "CN_DCC_ID")
      Call cls.SetValue(COL_CN.C_RB_WD_ID, "RB_WD_ID")
      
      For i = 1 To RowCount
         pData(COL_CN.C_DCC_DOC_NO) = cls.GetValue(COL_CN.C_DCC_DOC_NO)
         pData(COL_CN.C_SK_DOC_NO) = cls.GetValue(COL_CN.C_SK_DOC_NO)
         pData(COL_CN.C_SK_DOC_DATE) = ThaiDate(cls.GetValue(COL_CN.C_SK_DOC_DATE))
         pData(COL_CN.C_RB_DOC_NO) = cls.GetValue(COL_CN.C_RB_DOC_NO)
         pData(COL_CN.C_CN_AMT) = Format_Money(cls.GetValue(COL_CN.C_CN_AMT))
         pData(COL_CN.C_CN_W_MAP) = Format_Money(cls.GetValue(COL_CN.C_CN_W_MAP))
         pData(COL_CN.C_CN_C_MAP) = Format_Money(cls.GetValue(COL_CN.C_CN_C_MAP))
         pData(COL_CN.C_CN_V_MAP) = Format_Money(cls.GetValue(COL_CN.C_CN_V_MAP))
         pData(COL_CN.C_CN_O_MAP) = Format_Money(cls.GetValue(COL_CN.C_CN_O_MAP))
         pData(COL_CN.C_CN_S_MAP) = Format_Money(cls.GetValue(COL_CN.C_CN_S_MAP))
         pData(COL_CN.C_CN_VAT_MAP) = Format_Money(cls.GetValue(COL_CN.C_CN_VAT_MAP))
         pData(COL_CN.C_CN_TOT_MAP) = Format_Money(cls.GetValue(COL_CN.C_CN_TOT_MAP))
         pData(COL_CN.C_CN_DCC_ID) = cls.GetValue(COL_CN.C_CN_DCC_ID)
         pData(COL_CN.C_RB_WD_ID) = cls.GetValue(COL_CN.C_RB_WD_ID)
         
         mCArray.Add pData
      Next i
   
   End If
      
   Call CalculatePayAmount(True)
   
   mskDate.Text = mapDate
   
   Call_A2_GetMapInvoice = True

BEFORE_EXIT:
   Set cls = Nothing
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Call_A2_GetMapInvoice")
   err.Raise gErrhandler.LastErrNo, "Call_A2_GetMapInvoice", gErrhandler.LastErrMsg
End Function

Private Function Call_A2_LstInvoiceForMap() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   
   Dim sORG_ID As String
   Dim sBUDGET_YEAR As String
   Dim sTYPE_DOC_NO As String
   Dim sMAPPING_TYPE As String
   Dim InvDetail As String
   InvDetail = ""
   
   Dim sOutRenterName As String
   Dim strDetail As String

   Call_A2_LstInvoiceForMap = False
   
   sORG_ID = mskOrg.tag
   sBUDGET_YEAR = txtYear.Text
   sTYPE_DOC_NO = txtInvoiceNo.Text
   
    If chkType.value = vbChecked Then
      sMAPPING_TYPE = MAPPING_CN
   Else
      sMAPPING_TYPE = MAPPING_RCP
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TYPE_DOC_NO", sTYPE_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", GET_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_TYPE", sMAPPING_TYPE) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A2_LstInvoiceForMap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   txtDocNo.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   txtDocDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   mskDate.Text = txtDocDate.Text
   txtInvoiceDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "TYPE_DOC_DATE"))
   txtAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "INVOICE_AMT"))
   txtRemainAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_AMT"))
   txtPayAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "PAY_AMT"))
   txtRecoupAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "RECOUP_AMT"))
   txtOverAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "CREDIT_AMT"))
   mInvID = SASDGetValue(gSaSc, rcode, "INV_ID")
   mDccID = SASDGetValue(gSaSc, rcode, "DCC_ID")
   mOrgTask = SASDGetValue(gSaSc, rcode, "ORG_TASK")
   sOutRenterName = SASDGetValue(gSaSc, rcode, "RENTER_NAME")
   mRentYYYYMM = SASDGetValue(gSaSc, rcode, "RENT_YYYY_MM")
   
   txtRenter.Text = sOutRenterName
   txtRenter.tag = SASDGetValue(gSaSc, rcode, "RENTER_ID")
   txtCreateInvName.Text = SASDGetValue(gSaSc, rcode, "CREATE_INV_ORG_NAME")
   
'   strDetail = SASDGetValue(gSaSc, rcode, "RENT_MONTH_NAME")
'   strDetail = strDetail & "   (ค่าเช่าของปีงบประมาณ " & SASDGetValue(gSaSc, rcode, "BUDGET_YEAR") & ")"
   txtDetail.Text = SASDGetValue(gSaSc, rcode, "RENT_MONTH_NAME")
   
   mPayAmt = val(Unformat_Money(txtPayAmt.Text))
   mRecoupAmt = val(Unformat_Money(txtRecoupAmt.Text))
   gPayAmt = mPayAmt

   inv_W = val(SASDGetValue(gSaSc, rcode, "INV_W_AMT"))
   inv_C = val(SASDGetValue(gSaSc, rcode, "INV_C_AMT"))
   inv_V = val(SASDGetValue(gSaSc, rcode, "INV_V_AMT"))
   inv_O = val(SASDGetValue(gSaSc, rcode, "INV_O_AMT"))
   inv_S = val(SASDGetValue(gSaSc, rcode, "INV_S_AMT"))
   inv_VAT = val(SASDGetValue(gSaSc, rcode, "INV_VAT_AMT"))
   
    If inv_W > 0 Then
         InvDetail = "W = " & Format_Money(str(inv_W)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_W_AMT")) & ")"
    ElseIf inv_C > 0 Then
         InvDetail = "C = " & Format_Money(str(inv_C)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_C_AMT")) & ")"
    ElseIf inv_V > 0 Then
         InvDetail = "V = " & Format_Money(str(inv_V)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_V_AMT")) & ")"
   ElseIf inv_O > 0 Then
         InvDetail = "O = " & Format_Money(str(inv_O)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_O_AMT")) & ")"
   End If
     
    If inv_S > 0 Then
         If InvDetail <> "" Then InvDetail = InvDetail & ", "
         InvDetail = InvDetail & "S = " & Format_Money(str(inv_S)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_S_AMT")) & ")"
    End If
      
      If inv_VAT > 0 Then
         If InvDetail <> "" Then InvDetail = InvDetail & ", "
         InvDetail = InvDetail & "VAT = " & Format_Money(str(inv_VAT)) & " (คงเหลือ " & Format_Money(SASDGetValue(gSaSc, rcode, "REMAIN_VAT_AMT")) & ")"
      End If
      
      txtInvDetail.Text = InvDetail
   
   Call_A2_LstInvoiceForMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Call_A2_LstInvoiceForMap")
   err.Raise gErrhandler.LastErrNo, "Call_A2_LstInvoiceForMap", gErrhandler.LastErrMsg
End Function

Private Sub addVarJr(pSASD As Long)
On Error GoTo ErrHandle

   If Not mCArray_Jr.ItemCount > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "REC_HCOUNT", "0") Then GoTo BEFORE_EXIT
      GoTo BEFORE_EXIT
   End If
   
   Dim i As Long
   Dim j As Long
   Dim sTmpHeader As String
   Dim intRecCount As Integer
   
   intRecCount = 0
   For i = 1 To mCArray_Jr.ItemCount
      If mCArray_Jr(i, COL_JR.C_HEADER_FLAG) <> sTmpHeader Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "EF_TYPE", mCArray_Jr(i, COL_JR.C_EF_TYPE), val(mCArray_Jr(i, COL_JR.C_HEADER_FLAG))) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "JOURNAL_DESCRIPTION", mCArray_Jr(i, COL_JR.C_JOURNAL_DESCRIPTION), val(mCArray_Jr(i, COL_JR.C_HEADER_FLAG))) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "JR_ORG_ID", mCArray_Jr(i, COL_JR.C_JR_ORG_ID), val(mCArray_Jr(i, COL_JR.C_HEADER_FLAG))) Then GoTo BEFORE_EXIT
         sTmpHeader = mCArray_Jr(i, COL_JR.C_HEADER_FLAG)
         intRecCount = intRecCount + 1
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "REC_HCOUNT", intRecCount) Then GoTo BEFORE_EXIT
   
   j = 0
   
   For i = 1 To mCArray_Jr.ItemCount
      If mCArray_Jr(i, COL_JR.C_ACC_ID) <> "" Then
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "ACC_ID", mCArray_Jr(i, COL_JR.C_ACC_ID), val(mCArray_Jr(i, COL_JR.C_HEADER_FLAG)), j) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "DR_AMT", Unformat_Money(mCArray_Jr(i, COL_JR.C_DR_AMT)), val(mCArray_Jr(i, COL_JR.C_HEADER_FLAG)), j) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "CR_AMT", Unformat_Money(mCArray_Jr(i, COL_JR.C_CR_AMT)), val(mCArray_Jr(i, COL_JR.C_HEADER_FLAG)), j) Then GoTo BEFORE_EXIT
         j = j + 1
      Else
         If Not SASDAddVar_Array(gSaSc, pSASD, "REC_DCOUNT", j, val(mCArray_Jr(i, COL_JR.C_HEADER_FLAG))) Then GoTo BEFORE_EXIT
         j = 0
      End If
   Next i
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "addVarJr")
   err.Raise gErrhandler.LastErrNo, "addVarJr", gErrhandler.LastErrMsg
End Sub

Private Function Call_A2_InsMapInvoice() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim i As Long
   
   Dim sORG_ID As String
   Dim sBUDGET_YEAR As String
   Dim sMAPPING_DATE As String
   Dim sRECORDER_NAME As String
   Dim sRECORDER_POS As String
   Dim sRECORD_COUNT As String
   Dim sMappingType As String
   
   Dim sTotMap As Double

   Call_A2_InsMapInvoice = False
   
   sORG_ID = mskOrg.tag
   sBUDGET_YEAR = Trim$(txtYear.Text)
   mORG_ID = sORG_ID
   mBUDGET_YEAR = sBUDGET_YEAR
   sMAPPING_DATE = DateDMY2YMD(mskDate.Text)
   sRECORDER_NAME = Trim$(cboRecorder.Text)
   sRECORDER_POS = Trim$(txtPosition.Text)
   sRECORD_COUNT = mCArray.ItemCount - 1
   sTotMap = 0
   
   If chkType.value = vbChecked Then
      sMappingType = MAPPING_CN
   Else
      sMappingType = MAPPING_RCP
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_DATE", sMAPPING_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_NAME", sRECORDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_POS", sRECORDER_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INV_ID", mInvID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DCC_ID", mDccID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INVOICE_NO", Trim$(txtInvoiceNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_TYPE", sMappingType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", sRECORD_COUNT) Then GoTo BEFORE_EXIT
   
   For i = 0 To mCArray.ItemCount - 2
      If chkType.value = vbUnchecked Then
         sTotMap = val(Unformat_Money(mCArray(i + 1, COL.C_MAP_W_AMT))) + val(Unformat_Money(mCArray(i + 1, COL.C_MAP_C_AMT))) + _
                               val(Unformat_Money(mCArray(i + 1, COL.C_MAP_V_AMT))) + val(Unformat_Money(mCArray(i + 1, COL.C_MAP_O_AMT))) + _
                               val(Unformat_Money(mCArray(i + 1, COL.C_MAP_S_AMT))) + val(Unformat_Money(mCArray(i + 1, COL.C_MAP_VAT_AMT)))
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArray(i + 1, COL.C_RCP_ID), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_W_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_W_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_C_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_C_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_V_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_V_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_O_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_O_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_S_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_S_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_VAT_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_VAT_AMT)), i) Then GoTo BEFORE_EXIT
      Else
         sTotMap = val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_W_MAP))) + val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_C_MAP))) + _
                               val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_V_MAP))) + val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_O_MAP))) + _
                               val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_S_MAP))) + val(Unformat_Money(mCArray(i + 1, COL_CN.C_CN_VAT_MAP)))
         If Not SASDAddVar_Array(gSaSc, pSASD, "CN_DCC_ID", mCArray(i + 1, COL_CN.C_CN_DCC_ID), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RB_WD_ID", mCArray(i + 1, COL_CN.C_RB_WD_ID), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_W_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_W_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_C_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_C_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_V_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_V_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_O_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_O_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_S_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_S_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_VAT_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_VAT_MAP)), i) Then GoTo BEFORE_EXIT
      End If
   Next i
   
   If sTotMap = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนเงินที่ต้องการ Map อย่างน้อย 1 รหัสงาน ของทุกรายการ", ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   Call addVarJr(pSASD)
   
   If Not modUtil.CallService(gSaSc, "A2_InsMapInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mMappingID = SASDGetValue(gSaSc, rcode, "MAPPING_ID")

   Call_A2_InsMapInvoice = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Call_A2_InsMapInvoice")
   err.Raise gErrhandler.LastErrNo, "Call_A2_InsMapInvoice", gErrhandler.LastErrMsg
End Function

Private Function Call_A2_UpdMapInvoice() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long

   Dim sMAPPING_ID As String
   Dim sRECORDER_NAME As String
   Dim sRECORDER_POS As String
   Dim sMAPPING_DATE As String
   Dim sORG_ID As String
   Dim sBUDGET_YEAR As String
   Dim sRECORD_COUNT As String
   Dim sMappingType As String
   
   Dim i As Long

   Call_A2_UpdMapInvoice = False
   
   sORG_ID = mskOrg.tag
   sBUDGET_YEAR = Trim$(txtYear.Text)
   mORG_ID = sORG_ID
   mBUDGET_YEAR = sBUDGET_YEAR
   sMAPPING_DATE = DateDMY2YMD(mskDate.Text)
   sRECORDER_NAME = Trim$(cboRecorder.Text)
   sRECORDER_POS = Trim$(txtPosition.Text)
   sRECORD_COUNT = mCArray.ItemCount - 1
   sMAPPING_ID = mMappingID
   
   If chkType.value = vbChecked Then
      sMappingType = MAPPING_CN
   Else
      sMappingType = MAPPING_RCP
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCreateOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_DATE", sMAPPING_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_NAME", sRECORDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_POS", sRECORDER_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INV_ID", mInvID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DCC_ID", mDccID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INVOICE_NO", Trim$(txtInvoiceNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_ID", sMAPPING_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_TYPE", sMappingType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", sRECORD_COUNT) Then GoTo BEFORE_EXIT
   
   For i = 0 To mCArray.ItemCount - 2
      If chkType.value = vbUnchecked Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mCArray(i + 1, COL.C_RCP_ID), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_W_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_W_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_C_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_C_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_V_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_V_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_O_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_O_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_S_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_S_AMT)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_VAT_AMT", Unformat_Money(mCArray(i + 1, COL.C_MAP_VAT_AMT)), i) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar_Array(gSaSc, pSASD, "CN_DCC_ID", mCArray(i + 1, COL_CN.C_CN_DCC_ID), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RB_WD_ID", mCArray(i + 1, COL_CN.C_RB_WD_ID), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_W_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_W_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_C_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_C_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_V_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_V_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_O_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_O_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_S_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_S_MAP)), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAP_VAT_AMT", Unformat_Money(mCArray(i + 1, COL_CN.C_CN_VAT_MAP)), i) Then GoTo BEFORE_EXIT
      End If
   Next i
   
   Call addVarJr(pSASD)
   
   If Not modUtil.CallService(gSaSc, "A2_UpdMapInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Call_A2_UpdMapInvoice = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Call_A2_UpdMapInvoice")
   err.Raise gErrhandler.LastErrNo, "Call_A2_UpdMapInvoice", gErrhandler.LastErrMsg
End Function

Private Function Call_A2_DelMapInvoice() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long

   Dim sMAPPING_ID As String
   Dim sMAPPING_DATE As String
   Dim sORG_ID As String
   Dim sBUDGET_YEAR As String
   Dim sMAPPING_TYPE As String

   Dim i As Long

   Call_A2_DelMapInvoice = False
   
   sORG_ID = txtOrgName.tag
   sBUDGET_YEAR = Trim$(txtYear.Text)
   sMAPPING_DATE = DateDMY2YMD(mskDate.Text)
   sMAPPING_ID = mMappingID
   
   If chkType.value = vbChecked Then
      sMAPPING_TYPE = MAPPING_CN
   ElseIf chkType.value = vbUnchecked Then
      sMAPPING_TYPE = MAPPING_RCP
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCreateOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INVOICE_NO", Trim$(txtInvoiceNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_DATE", sMAPPING_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_ID", sMAPPING_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_TYPE", sMAPPING_TYPE) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A2_DelMapInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Call_A2_DelMapInvoice = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Call_A2_DelMapInvoice")
   err.Raise gErrhandler.LastErrNo, "Call_A2_DelMapInvoice", gErrhandler.LastErrMsg
End Function

Private Sub cboRecorder_Change()
On Error GoTo ErrHandle
   
   txtPosition.Text = cboRecorder.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecorder_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cborecorder_Click()
On Error GoTo ErrHandle

   txtPosition.Text = cboRecorder.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cborecorder_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkType_Click()
On Error GoTo ErrHandle
   If iMode = Add Then
         txtInvoiceNo.Text = ""
         mInvID = ""
         mDccID = ""
         txtInvoiceDate.Text = ""
         txtDocNo.Text = ""
         txtDocDate.Text = ""
         mskDate.Text = gConstMskDate
         txtAmt.Text = ""
         txtRemainAmt.Text = ""
         txtRenter.Text = ""
         txtRenter.tag = ""
         txtPayAmt.Text = ""
         txtOverAmt.Text = ""
         txtRecoupAmt.Text = ""
         txtCreateInvName.Text = ""
   End If

   Call chkMappingType
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkMappingType()
On Error GoTo ErrHandle

   If chkType.value = vbChecked Then
      mskOrg.Enabled = True
      cmdOrg.Enabled = True
      lblOrg.ForeColor = CONST_TEXT_BLUE
      lblDate.FontUnderline = True
      Call initGrid(MAPPING_CN)
   Else
      mskOrg.Enabled = False
      cmdOrg.Enabled = False
      Call DefaultOrg
      lblOrg.ForeColor = CONST_TEXT_BLACK
      lblDate.FontUnderline = False
      Call initGrid
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkMappingType")
   err.Raise gErrhandler.LastErrNo, "chkMappingType", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearData
   txtYear.Text = gUser.Default_Budget_Year
   chkClearData = False
   Call DefaultOrg
   Call SetLocalMode(Add)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If chkType.Visible And chkType.Enabled Then
      chkType.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   
   Dim frm As frmACCS250
   Set frm = New frmACCS250
   
   Dim i As Long
   Dim lngPlusColCheck As Long
   Dim pData() As String
   Dim sMappingType As String
   
   lngPlusColCheck = 1
   
   If Not AccValidate_BudgetYear(txtYear.Text, lblYear.Caption, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Lengh(txtInvoiceNo.Text, lblInvoiceNo.Caption, 1, 20, True) Then
      mLock.UnlockUI
      If txtInvoiceNo.Visible And txtInvoiceNo.Enabled Then
         txtInvoiceNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtInvoiceDate.Text = "" Then
      If Not Call_A2_LstInvoiceForMap Then
         mLock.UnlockUI
         If txtInvoiceNo.Visible And txtInvoiceNo.Enabled Then
            txtInvoiceNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   frm.P_BUDGET_YEAR = txtYear.Text
   frm.P_ORG_ID = mskOrg.tag
   frm.P_SELECTED_ARRAY = mCArray
   frm.P_RENTER_ID = txtRenter.tag
   frm.P_RENT_YYYY_MM = mRentYYYYMM
   
   If chkType.value = vbChecked Then
      sMappingType = MAPPING_CN
   Else
      sMappingType = MAPPING_RCP
   End If
   
   frm.P_MAPPING_TYPE = sMappingType
   
   If mOrgTask = ORG_TASK_M_CODE Then
      frm.P_REVENUE_TYPE_ID = REVENUE_TYPE_ID_M
   Else
      frm.P_REVENUE_TYPE_ID = REVENUE_TYPE_ID_OTHER
   End If
      
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECT_CANCEL Then
      If sMappingType = MAPPING_CN Then
         Call tmpArray.Init(COL_CN.C_COUNT + lngPlusColCheck)
      Else
         Call tmpArray.Init(COL.C_COUNT + lngPlusColCheck)
      End If
      
      tmpArray.Clear
      Call CloneCGridArray(frm.P_RCP_DATA, tmpArray)
      
      If mCArray.ItemCount > 0 Then Call mCArray.Remove(mCArray.ItemCount)
      
      For i = 1 To tmpArray.ItemCount
         If tmpArray(i, COL_CHECK) = vbChecked Then
            If sMappingType = MAPPING_CN Then
               ReDim pData(COL_CN.C_COUNT) As String
               pData(COL_CN.C_DCC_DOC_NO) = tmpArray(i, COL_CN.C_DCC_DOC_NO + lngPlusColCheck)
               pData(COL_CN.C_SK_DOC_NO) = tmpArray(i, COL_CN.C_SK_DOC_NO + lngPlusColCheck)
               pData(COL_CN.C_SK_DOC_DATE) = tmpArray(i, COL_CN.C_SK_DOC_DATE + lngPlusColCheck)
               pData(COL_CN.C_RB_DOC_NO) = tmpArray(i, COL_CN.C_RB_DOC_NO + lngPlusColCheck)
               pData(COL_CN.C_CN_AMT) = tmpArray(i, COL_CN.C_CN_AMT + lngPlusColCheck)
               pData(COL_CN.C_CN_W_MAP) = tmpArray(i, COL_CN.C_CN_W_MAP + lngPlusColCheck)
               pData(COL_CN.C_CN_C_MAP) = tmpArray(i, COL_CN.C_CN_C_MAP + lngPlusColCheck)
               pData(COL_CN.C_CN_V_MAP) = tmpArray(i, COL_CN.C_CN_V_MAP + lngPlusColCheck)
               pData(COL_CN.C_CN_O_MAP) = tmpArray(i, COL_CN.C_CN_O_MAP + lngPlusColCheck)
               pData(COL_CN.C_CN_S_MAP) = tmpArray(i, COL_CN.C_CN_S_MAP + lngPlusColCheck)
               pData(COL_CN.C_CN_VAT_MAP) = tmpArray(i, COL_CN.C_CN_VAT_MAP + lngPlusColCheck)
               pData(COL_CN.C_CN_TOT_MAP) = tmpArray(i, COL_CN.C_CN_TOT_MAP + lngPlusColCheck)
               pData(COL_CN.C_CN_DCC_ID) = tmpArray(i, COL_CN.C_CN_DCC_ID + lngPlusColCheck)
               pData(COL_CN.C_RB_WD_ID) = tmpArray(i, COL_CN.C_RB_WD_ID + lngPlusColCheck)
               
            Else
               ReDim pData(COL.C_COUNT) As String
               
               pData(COL.C_RCP_DATE) = tmpArray(i, COL.C_RCP_DATE + lngPlusColCheck)
               pData(COL.C_RCP_NO) = tmpArray(i, COL.C_RCP_NO + lngPlusColCheck)
               pData(COL.C_RCP_RENT_YM) = tmpArray(i, COL.C_RCP_RENT_YM + lngPlusColCheck)
               pData(COL.C_TREASURY_RCP_DATE) = tmpArray(i, COL.C_TREASURY_RCP_DATE + lngPlusColCheck)
               pData(COL.C_RCP_AMT) = tmpArray(i, COL.C_RCP_AMT + lngPlusColCheck)
               pData(COL.C_MAP_W_AMT) = tmpArray(i, COL.C_MAP_W_AMT + lngPlusColCheck)
               pData(COL.C_MAP_C_AMT) = tmpArray(i, COL.C_MAP_C_AMT + lngPlusColCheck)
               pData(COL.C_MAP_V_AMT) = tmpArray(i, COL.C_MAP_V_AMT + lngPlusColCheck)
               pData(COL.C_MAP_O_AMT) = tmpArray(i, COL.C_MAP_O_AMT + lngPlusColCheck)
               pData(COL.C_MAP_S_AMT) = tmpArray(i, COL.C_MAP_S_AMT + lngPlusColCheck)
               pData(COL.C_MAP_VAT_AMT) = tmpArray(i, COL.C_MAP_VAT_AMT + lngPlusColCheck)
               pData(COL.C_TOT_MAP_AMT) = tmpArray(i, COL.C_TOT_MAP_AMT + lngPlusColCheck)
               pData(COL.C_RCP_ID) = tmpArray(i, COL.C_RCP_ID + lngPlusColCheck)
               pData(COL.C_ORG_TASK) = tmpArray(i, COL.C_ORG_TASK + lngPlusColCheck)
            End If
            
            mCArray.Add pData
         End If
      Next i
      
      mCGridEx.Rebind
      Call CalculatePayAmount
   End If
   
   Unload frm
   
'   Call CalculatePayAmount
   Call CheckHaveDataInGrid
      
BEFORE_EXIT:
   Set frm = Nothing
   Set tmpArray = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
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
      Call ClearData
      Call SetLocalMode(Initial)
   ElseIf iMode = edit Then
      If Not Call_A2_GetMapInvoice Then
         GoTo BEFORE_EXIT
      End If
      Call SetLocalMode(Ready)
   End If
   
   mLock.UnlockUI
   If cmdAdd.Visible And cmdAdd.Enabled Then
      cmdAdd.SetFocus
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

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)
   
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

   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   
   If Not Call_A2_DelMapInvoice Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   Call SetLocalMode(Initial)
   mLock.UnlockUI
   If cmdAdd.Visible And cmdAdd.Enabled Then
      cmdAdd.SetFocus
   End If
   
   chkClearData = False
   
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

Private Sub cmdDeleteList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim remainAmt As Double
   
   If chkType.value = vbChecked Then
      If MsgBox(GetMsg(Delete_Data_Confirm, "ใบลดหนี้ค่าเช่า"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
   Else
      If MsgBox(GetMsg(Delete_Data_Confirm, "ใบเสร็จรับเงิน"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mCArray.ItemCount = 2 Then
      mCArray.Clear
   Else
      Call mCArray.Remove(grdData.Row)
   End If
   mCGridEx.Rebind
   
   If mCArray.ItemCount > 0 Then Call mCArray.Remove(mCArray.ItemCount)
   
   If mCArray.ItemCount <= 0 Then
         If chkType.value = vbChecked Then
            txtRecoupAmt.Text = "-"
         Else
            txtPayAmt.Text = "-"
         End If
         
         txtPayAmt.Text = Format_Money(str(mPayAmt))
         txtRecoupAmt.Text = Format_Money(str(mRecoupAmt))
         remainAmt = val(Unformat_Money(txtAmt.Text)) - mPayAmt - mRecoupAmt
         
         If remainAmt >= 0 Then
            txtRemainAmt.Text = Format_Money(str(remainAmt))
            txtOverAmt.Text = "-"
         Else
            txtRemainAmt.Text = "-"
             txtOverAmt.Text = Format_Money(str(remainAmt * -1))
         End If
   Else
      Call CalculatePayAmount
   End If
      
   Call CheckHaveDataInGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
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
         frm2.P_DOC_TYPE = "A211"
         frm2.P_DOC_ID = mMappingID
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetLocalMode(edit)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Visible And mskDate.Enabled Then
      mskDate.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle
   
   If Not EditDetail Then GoTo BEFORE_EXIT

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdInvoiceNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS249
   Set frm = New frmACCS249
   Dim InvDetail As String
   
   InvDetail = ""
   
   If Not AccValidate_BudgetYear(txtYear.Text, lblYear.Caption, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   frm.P_ORG_ID = mskOrg.tag
   frm.P_BUDGET_YEAR = txtYear.Text
   frm.P_OUTPUT_OPTION = LIST_OPTION
   
    If chkType.value = vbChecked Then
      frm.P_MAPPING_TYPE = MAPPING_CN
   Else
      frm.P_MAPPING_TYPE = MAPPING_RCP
   End If
   
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECT_CANCEL Then
      txtInvoiceNo.Text = frm.P_TYPE_DOC_NO
      mInvID = frm.P_INV_ID
      mDccID = frm.P_DCC_ID
      txtInvoiceDate.Text = frm.P_TYPE_DOC_DATE
      txtDocNo.Text = frm.P_DOC_NO
      txtDocDate.Text = frm.P_DOC_DATE
      mskDate.Text = txtDocDate.Text
      txtAmt.Text = frm.P_INVOICE_AMT
      txtRemainAmt.Text = frm.P_REMAIN_AMT
      txtRenter.Text = frm.P_RENTER_NAME
      txtRenter.tag = frm.P_RENTER_ID
      txtPayAmt.Text = frm.P_PAY_AMT
      txtOverAmt.Text = frm.P_CREDIT_AMT
      mOrgTask = frm.P_ORG_TASK
      txtCreateInvName.Text = frm.P_CREATE_INV_ORG_NAME
      txtRecoupAmt.Text = frm.P_RECOUP_AMT
      txtDetail.Text = frm.P_RENT_MONTH_YEAR
      mRentYYYYMM = frm.P_RENT_YYYY_MM
      
      inv_W = val(Unformat_Money(frm.P_INV_W_AMT))
      inv_C = val(Unformat_Money(frm.P_INV_C_AMT))
      inv_V = val(Unformat_Money(frm.P_INV_V_AMT))
      inv_O = val(Unformat_Money(frm.P_INV_O_AMT))
      inv_S = val(Unformat_Money(frm.P_INV_S_AMT))
      inv_VAT = val(Unformat_Money(frm.P_INV_VAT_AMT))
      
      If inv_W > 0 Then
         InvDetail = "W = " & frm.P_INV_W_AMT & " (คงเหลือ " & frm.P_REMAIN_W & ")"
      ElseIf inv_C > 0 Then
         InvDetail = "C = " & frm.P_INV_C_AMT & " (คงเหลือ " & frm.P_REMAIN_C & ")"
      ElseIf inv_V > 0 Then
         InvDetail = "V = " & frm.P_INV_V_AMT & " (คงเหลือ " & frm.P_REMAIN_V & ")"
     ElseIf inv_O > 0 Then
         InvDetail = "O = " & frm.P_INV_O_AMT & " (คงเหลือ " & frm.P_REMAIN_O & ")"
     End If
     
      If inv_S > 0 Then
         If InvDetail <> "" Then InvDetail = InvDetail & ", "
         InvDetail = InvDetail & "S = " & frm.P_INV_S_AMT & " (คงเหลือ " & frm.P_REMAIN_S & ")"
      End If
      
      If inv_VAT > 0 Then
         If InvDetail <> "" Then InvDetail = InvDetail & ", "
         InvDetail = InvDetail & "VAT = " & frm.P_INV_VAT_AMT & " (คงเหลือ " & frm.P_REMAIN_VAT & ")"
      End If
      
      txtInvDetail.Text = InvDetail
      
   End If
   
   mPayAmt = val(Unformat_Money(txtPayAmt.Text))
   mRecoupAmt = val(Unformat_Money(txtRecoupAmt.Text))
   
   Unload frm
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInvoiceNo_Click")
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

   If Not OnCmdOrgClick(mskOrg, txtOrgName) Then
      GoTo BEFORE_EXIT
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

Private Function pLookUpJr() As Boolean
On Error GoTo ErrHandle
   
   Dim frm As frmACCS231j
   Set frm = New frmACCS231j
   
   Set mCArray_Jr = New CgrdArray
   Call mCArray_Jr.Init(COL_JR.C_COUNT)
   
   Dim sMappingType As String
   Dim sRcpId() As String
   Dim sTotMapAmt() As String
   Dim sTotMapRbAmt() As String
   Dim sCnDccId() As String
   Dim sRbWdId() As String
   Dim sShowFlag As String
   Dim i As Long
     
   pLookUpJr = False
   
   ReDim sRcpId(mCArray.ItemCount - 1) As String
   ReDim sTotMapAmt(mCArray.ItemCount - 1) As String
   ReDim sTotMapRbAmt(mCArray.ItemCount - 1) As String
   ReDim sCnDccId(mCArray.ItemCount - 1) As String
   ReDim sRbWdId(mCArray.ItemCount - 1) As String

   If chkType.value = vbChecked Then
      sMappingType = MAPPING_CN
      
      For i = 1 To mCArray.ItemCount - 1
         sCnDccId(i - 1) = mCArray(i, COL_CN.C_CN_DCC_ID)
         sRbWdId(i - 1) = mCArray(i, COL_CN.C_RB_WD_ID)
         
         If mCArray(i, COL_CN.C_CN_DCC_ID) <> "" Then
            sTotMapAmt(i - 1) = Unformat_Money(mCArray(i, COL_CN.C_CN_TOT_MAP))
            sTotMapRbAmt(i - 1) = "0"
         Else
            sTotMapAmt(i - 1) = "0"
            sTotMapRbAmt(i - 1) = Unformat_Money(mCArray(i, COL_CN.C_CN_TOT_MAP))
         End If
      Next i
      
   Else
      sMappingType = MAPPING_RCP
      
      For i = 1 To mCArray.ItemCount - 1
         sRcpId(i - 1) = mCArray(i, COL.C_RCP_ID)
         sTotMapAmt(i - 1) = Unformat_Money(mCArray(i, COL.C_TOT_MAP_AMT))
      Next i
      
   End If
   
   frm.pBudgetYear = Trim$(txtYear.Text)
   frm.pOrgID = mskOrg.tag
   frm.pMappingType = sMappingType
   frm.pMappingDate = DateDMY2YMD(mskDate.Text)
   frm.pInvId = mInvID
   frm.pDccId = mDccID
   frm.pRecCount = mCArray.ItemCount - 1 ' ลบ 1 ไม่รวมบรรทัด "รวม"
   frm.pRcpId = sRcpId
   frm.pTotMapAmt = sTotMapAmt
   frm.pTotMapRbAmt = sTotMapRbAmt
   frm.pCnDccId = sCnDccId
   frm.pRbWdId = sRbWdId
   
   If Not frm.LoadData(True) Then
      If frm.pShowFalg = "N" Then pLookUpJr = True
      GoTo BEFORE_EXIT
   End If
   
   frm.Show vbModal
   
   If frm.pCancel Then
      GoTo BEFORE_EXIT
   End If
   
   Call CloneCGridArray(frm.pJournal, mCArray_Jr)
   
   pLookUpJr = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "pLookUpJr")
   err.Raise gErrhandler.LastErrNo, "pLookUpJr", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not pLookUpJr Then GoTo BEFORE_EXIT
      
   If iMode = Add Then
      If Not Call_A2_InsMapInvoice Then
         GoTo BEFORE_EXIT
      End If
   ElseIf iMode = edit Then
      If Not Call_A2_UpdMapInvoice Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Call_A2_GetMapInvoice Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode(Ready)
   
   mLock.UnlockUI
   If cmdAdd.Visible And cmdAdd.Enabled Then
      cmdAdd.SetFocus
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS231s
   Set frm = New frmACCS231s
   
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECT_CANCEL Then
      mMappingID = frm.P_MAPPING_ID
      mORG_ID = frm.P_ORG_ID
      mBUDGET_YEAR = frm.P_BUDGET_YEAR
      If Not Call_A2_GetMapInvoice Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   Unload frm
   
   If grdData.RowCount > 0 Then
      Call SetLocalMode(Ready)
   Else
      Call SetLocalMode(Initial)
   End If
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   If cmdAdd.Visible And cmdAdd.Enabled Then
      cmdAdd.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData
   mRentYYYYMM = ""
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   cmdOrg.Enabled = False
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

'==================================== Button ====================================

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmACCS231 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   If Not grdData.Row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.Row = mCArray.ItemCount Then
      cmdDeleteList.Enabled = False
      cmdEditList.Enabled = False
   Else
      cmdDeleteList.Enabled = True
      cmdEditList.Enabled = True
   End If
   
   If chkType.value = Unchecked Then
         txtMapW.Text = mCArray(grdData.Row, COL.C_MAP_W_AMT)
         txtMapC.Text = mCArray(grdData.Row, COL.C_MAP_C_AMT)
         txtMapV.Text = mCArray(grdData.Row, COL.C_MAP_V_AMT)
         txtMapO.Text = mCArray(grdData.Row, COL.C_MAP_O_AMT)
         txtMapS.Text = mCArray(grdData.Row, COL.C_MAP_S_AMT)
         txtMapVAT.Text = mCArray(grdData.Row, COL.C_MAP_VAT_AMT)
   Else
         txtMapW.Text = mCArray(grdData.Row, COL_CN.C_CN_W_MAP)
         txtMapC.Text = mCArray(grdData.Row, COL_CN.C_CN_C_MAP)
         txtMapV.Text = mCArray(grdData.Row, COL_CN.C_CN_V_MAP)
         txtMapO.Text = mCArray(grdData.Row, COL_CN.C_CN_O_MAP)
         txtMapS.Text = mCArray(grdData.Row, COL_CN.C_CN_S_MAP)
         txtMapVAT.Text = mCArray(grdData.Row, COL_CN.C_CN_VAT_MAP)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   Call ClearAllDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInvoiceNo_Change()
On Error GoTo ErrHandle

   mInvID = ""
   mDccID = ""
   txtInvoiceDate.Text = ""
   txtDocNo.Text = ""
   txtDocDate.Text = ""
   mskDate.Text = gConstMskDate
   txtAmt.Text = ""
   txtRemainAmt.Text = ""
   txtRenter.Text = ""
   txtRenter.tag = ""
   txtPayAmt.Text = ""
   txtOverAmt.Text = ""
   txtRecoupAmt.Text = ""
   txtCreateInvName.Text = ""
   txtInvDetail.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInvoiceNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInvoiceNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtInvoiceNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInvoiceNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInvoiceNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If txtInvoiceNo.Text = "" Then
      MsgBox GetMsg(Missing_Data, lblInvoiceNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtInvoiceNo.Visible And txtInvoiceNo.Enabled Then
         txtInvoiceNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not Call_A2_LstInvoiceForMap Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtInvoiceNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPosition)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   Call ClearAllDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearAllDetail()
On Error GoTo ErrHandle

   txtInvoiceNo.Text = ""
   
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataChangeHead")
   err.Raise gErrhandler.LastErrNo, "ClearDataChangeHead", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


