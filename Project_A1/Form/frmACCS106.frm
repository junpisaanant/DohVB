VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS106 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11955
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   11955
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   23
      Top             =   6740
      Width           =   1365
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2805
      TabIndex        =   21
      Top             =   6740
      Width           =   1365
   End
   Begin VB.CommandButton cmdSearchEX 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4230
      TabIndex        =   22
      Top             =   6740
      Width           =   1365
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1395
      TabIndex        =   20
      Top             =   6740
      Width           =   1365
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   19
      Top             =   6740
      Width           =   1365
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.CheckBox chkPayType 
         BackColor       =   &H00FFFFFF&
         Caption         =   "จ่ายเป็นงวด"
         Height          =   225
         Left            =   6150
         TabIndex        =   52
         Top             =   2930
         Width           =   1200
      End
      Begin EMS.SmartTextBox txtP101Date 
         Height          =   315
         Left            =   7605
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   1275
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
      Begin VB.ComboBox cboVatType 
         Height          =   315
         Left            =   3457
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   2475
         Width           =   2955
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   675
         Left            =   3450
         TabIndex        =   18
         Top             =   4905
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   33
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
            Left            =   3510
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   41
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   40
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   39
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   38
            Top             =   60
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdF101 
         Caption         =   "..."
         Height          =   315
         Left            =   5797
         TabIndex        =   5
         Top             =   1275
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Left            =   4207
         TabIndex        =   2
         Top             =   870
         Width           =   375
      End
      Begin VB.CommandButton cmdFindSupplier 
         Caption         =   "..."
         Height          =   315
         Left            =   4207
         TabIndex        =   16
         Top             =   4500
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   4627
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   2085
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF101 
         Height          =   315
         Left            =   3450
         TabIndex        =   4
         Top             =   1275
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtF128 
         Height          =   315
         Left            =   3450
         TabIndex        =   6
         Top             =   1680
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   3450
         TabIndex        =   7
         Top             =   2085
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtAmt 
         Height          =   315
         Left            =   3450
         TabIndex        =   11
         Top             =   2880
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtSupplierCode 
         Height          =   315
         Left            =   3450
         TabIndex        =   15
         Top             =   4500
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtSupplierName 
         Height          =   315
         Left            =   4620
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   4500
         Width           =   3885
         _ExtentX        =   6853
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   4620
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   870
         Width           =   4125
         _ExtentX        =   7276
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Left            =   3450
         TabIndex        =   1
         Top             =   870
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtFineAmt 
         Height          =   315
         Left            =   3450
         TabIndex        =   14
         Top             =   4095
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtVatRate 
         Height          =   315
         Left            =   6510
         TabIndex        =   10
         Top             =   2475
         Width           =   435
         _ExtentX        =   767
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   12632256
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
      Begin EMS.SmartTextBox txtAmt_NoVat 
         Height          =   315
         Left            =   3450
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   3285
         Width           =   2295
         _ExtentX        =   4048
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
      Begin EMS.SmartTextBox txtVat 
         Height          =   315
         Left            =   6450
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   3285
         Width           =   2295
         _ExtentX        =   4048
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
      Begin EMS.SmartTextBox txtTotalAmt 
         Height          =   315
         Left            =   3450
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   3690
         Width           =   2295
         _ExtentX        =   4048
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่  พ.1-01"
         Height          =   195
         Left            =   6540
         TabIndex        =   50
         Top             =   1275
         Width           =   945
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "(กรณีที่ไม่มีค่าปรับ ให้ใส่ 0 )"
         Height          =   195
         Left            =   5880
         TabIndex        =   49
         Top             =   4155
         Width           =   2085
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมราคา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2715
         TabIndex        =   48
         Top             =   3750
         Width           =   630
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "VAT"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6000
         TabIndex        =   46
         Top             =   3345
         Width           =   345
      End
      Begin VB.Label lblAmt_NoVat 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ก่อน VAT"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2640
         TabIndex        =   44
         Top             =   3345
         Width           =   705
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "%"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7050
         TabIndex        =   45
         Top             =   2535
         Width           =   120
      End
      Begin VB.Label lblVatType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทภาษี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2490
         TabIndex        =   43
         Top             =   2535
         Width           =   855
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2730
         TabIndex        =   42
         Top             =   4905
         Width           =   675
      End
      Begin VB.Label lblFine 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ค่าปรับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2865
         TabIndex        =   32
         Top             =   4155
         Width           =   480
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2655
         TabIndex        =   31
         Top             =   930
         Width           =   690
      End
      Begin VB.Label lblSupplier 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้ขาย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2970
         TabIndex        =   30
         Top             =   4560
         Width           =   375
      End
      Begin VB.Label lblAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2580
         TabIndex        =   29
         Top             =   2940
         Width           =   765
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2505
         TabIndex        =   28
         Top             =   2145
         Width           =   840
      End
      Begin VB.Label lblF128 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ พ.1-28/สัญญา"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1965
         TabIndex        =   27
         Top             =   1740
         Width           =   1380
      End
      Begin VB.Label lblF101 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ พ.1-01"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   2490
         TabIndex        =   26
         Top             =   1335
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   25
      Top             =   6740
      Width           =   1365
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   24
      Top             =   6740
      Width           =   1365
   End
End
Attribute VB_Name = "frmACCS106"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS106"
Private Const SCREEN_ID = gA1_FORM_F128_CODE
Private Const TITLE_NAME = "บันทึก พ.1-28"
Private CountAct As Long
Private smode As Enum_ScrMode

Private Enum COL
   C_ID = 0
   C_CUS_CODE
   C_CUS_NAME
   C_COUNT
End Enum

Private m_Org_ID As String
Private m_F128_ID As String
Private m_F101_ID As String
Private m_F101_DATE As String
Private m_RESERVE_ID As String

Private s_F128_ID As String
Private s_Org_ID As String
Private s_Org_Code As String
Private s_ORG_NAME As String
Private s_F101_ID As String
Private s_F101_NO As String
Private s_F128_NO As String
Private s_F128_DATE As String
Private s_TOTAL_AMT As String
Private s_FINE_AMT As String
Private s_SUPPLIER_ID As String
Private s_SUPPLIER_CODE As String
Private s_SUPPLIER_NAME As String
Private s_REMARK As String
Private s_DOC_STATUS As String
Private s_VAT_TYPE As String
Private s_VAT_RATE As String
Private s_VAT_AMT As String
Private s_TOTAL_AMT_NOVAT As String
Private s_CREATE_USER As String
Private s_CREATE_DATETIME As String
Private s_UPDATE_USER As String
Private s_UPDATE_DATETIME As String
Private mReserveBudgetYear As String
Private sF101Date As String
Private s_PAY_TYPE As String
 
Private mClsOrg As clsOrg
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String
Dim blnEOF As Boolean

Private mFrmDebitMoney As Form
Private mFromDebit As Boolean
Private mBlnFirstActive As Boolean

Public Property Let P_FROM_DEBIT(bFromDebit As Boolean)
   mFromDebit = bFromDebit
End Property

Public Property Let P_FORM_DEBIT_MONEY(pFrmDebit As Form)
   Set mFrmDebitMoney = pFrmDebit
End Property

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(mskOrg, i)
   Call SetCtrlProperty(cmdFind, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   
   Call SetSmartTextBoxProperty(txtF101, i)
   Call SetCtrlProperty(cmdF101, i)
   
   Call SetSmartTextBoxProperty(txtF128, i, , , gMaxLengthDocNo)
   
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdCalen, i)
   
   Call SetCtrlProperty(cboVatType, i)
   Call SetSmartTextBoxProperty(txtVatRate, i, , eNumberOnly, 2, Align_Right)
   
   Call SetSmartTextBoxProperty(txtAmt, i, , eCurrency)
   Call SetCtrlProperty(chkPayType, i)
   
   Call SetSmartTextBoxProperty(txtAmt_NoVat, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtVat, i, True, eCurrency)
   
   Call SetSmartTextBoxProperty(txtFineAmt, i, , eCurrency)
   
   Call SetSmartTextBoxProperty(txtSupplierCode, i, , , gMaxLengthSupplierCode, Align_Center)
   Call SetCtrlProperty(cmdFindSupplier, i)
   Call SetSmartTextBoxProperty(txtSupplierName, i, True)
   
   Call SetSmartTextBoxProperty(txtRemark, i, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearchEX, i)
   
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub cboVatType_Click()
On Error GoTo ErrHandle

   If cboVatType.listindex = 0 Then
      txtVatRate.Enabled = True
      txtVatRate.TabStop = True
      txtAmt_NoVat.text = Format_Number(str$(Val(UnFormat_Number(txtAmt.text)) * 100 / (100 + Val(txtVatRate.text))), , , True)
      txtVat.text = Format_Number(UnFormat_Number(txtAmt.text) - UnFormat_Number(txtAmt_NoVat.text), , , True)
      txtTotalAmt.text = Format_Number(Val(UnFormat_Number(txtAmt_NoVat.text)) + Val(UnFormat_Number(txtVat.text)), , , True)
   
   ElseIf cboVatType.listindex = 1 Then
      txtVatRate.Enabled = True
      txtVatRate.TabStop = True
      txtAmt_NoVat.text = Format_Number(Val(UnFormat_Number(txtAmt.text)))
      txtVat.text = Format_Number(str$(Val(UnFormat_Number(txtAmt.text)) * Val(txtVatRate.text) / 100), , , True)
      txtTotalAmt.text = Format_Number(Val(UnFormat_Number(txtAmt_NoVat.text)) + Val(UnFormat_Number(txtVat.text)), , , True)
   
   ElseIf cboVatType.listindex = 2 Then
      txtVatRate.Enabled = False
      txtVatRate.TabStop = False
      txtVatRate.text = "0"
      txtAmt_NoVat.text = Format_Number(Val(UnFormat_Number(txtAmt.text)))
      txtVat.text = "0"
      txtTotalAmt.text = Format_Number(Val(UnFormat_Number(txtAmt.text)))
      
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboVatType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnPayTypeChange()
On Error GoTo ErrHandle

   If chkPayType.value = vbUnchecked Then
      txtFineAmt.text = ""
      txtFineAmt.Enabled = True
      lblFine.ForeColor = CONST_TEXT_BLUE
   Else
      txtFineAmt.text = "0"
      txtFineAmt.Enabled = False
      lblFine.ForeColor = CONST_TEXT_BLACK
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnPayTypeChange")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub chkPayType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call OnPayTypeChange
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkPayType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkPayType_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call OnPayTypeChange
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkPayType_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   smode = Add
   
   Call ClearField(True)
   If gUser.ORG_CENTER <> "Y" Then
      mskOrg.Enabled = False
      txtOrgName.Enabled = False
      cmdFind.Enabled = False
   End If
   
   Call SetMode(Me, smode)
   Call SetLocalMode(smode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdCalen_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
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

   If smode = edit Then
      If Not LoadGetF128 Then GoTo BEFORE_EXIT
      
      smode = Ready
      Call SetMode(Me, smode)
      Call SetLocalMode(smode)

   ElseIf smode = Add Then
   
      Call ClearField(True)
      
      smode = Initial
      Call SetMode(Me, smode)
      Call SetLocalMode(smode)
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

   If MsgBox(GetMsg(Delete_Data_Confirm, " พ.1-28 "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearField(True)
   Call Form_Load
            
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

   smode = edit

   mskOrg.Enabled = False
   txtOrgName.Enabled = False
   cmdFind.Enabled = False
   
   Call SetMode(Me, smode)
   Call SetLocalMode(smode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mFromDebit Then
      Dim debitLock As clsLockUI
      Set debitLock = mFrmDebitMoney.P_LOCKUI
      If Not mFrmDebitMoney Is Nothing Then
         mFrmDebitMoney.P_RETURN_FROM_106 = True
         debitLock.LockUI
         mFrmDebitMoney.P_RESERVE_ID = m_RESERVE_ID
         If Not m_RESERVE_ID = "" Then
            If m_RESERVE_ID <> "" And mReserveBudgetYear <> "" Then
               mFrmDebitMoney.cboBudgetYear.text = mReserveBudgetYear
            End If
            mFrmDebitMoney.P_REF_DOC_TYPE = gREF_DOC_TYPE_F128
            
            mFrmDebitMoney.txtF101No.text = txtF101.text
            mFrmDebitMoney.P_REF_DOC_ID = m_F128_ID
            mFrmDebitMoney.P_DOC_REQ_TYPE = gDOC_REQ_TYPE_A1
   
            mFrmDebitMoney.txtRefDocNo.text = txtF128.text
            mFrmDebitMoney.P_REF_DOC_DATE = DateDMY2YMD(mskDate.text)
            mFrmDebitMoney.txtDocAmt.text = txtTotalAmt.text
            
            Call mFrmDebitMoney.Invoke_RefDocNoChange
         End If
         
         If Not mFrmDebitMoney.txtRefDocNo.Enabled Then
            If Not m_F128_ID = "" Then
               mFrmDebitMoney.cmdNewF128.Enabled = False
            End If
            mFrmDebitMoney.mskDebitDate.Enabled = True
            mLock.UnlockUI
         End If
         debitLock.UnlockUI
      End If
   End If

   Call DoExit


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

Private Sub cmdF101_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS103s
Dim sOrgCode As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

Set frm = New frmACCS103s
      
      frm.g_FRM_FLAG = "106"
      frm.g_Service_Option = "B"
      If mskOrg.text <> gConstOrgAddressFormat Then
         If Not GetOrg_Acc(mClsOrg, mskOrg, ALL_ORG) Then GoTo BEFORE_EXIT
         txtOrgName.text = mClsOrg.ORG_NAME
         frm.P_ORG_ID = mClsOrg.ORG_ID
         frm.P_ORG_CODE = mClsOrg.ORG_FULLCODE
         frm.P_ORG_NAME = mClsOrg.ORG_NAME
      Else
         frm.P_ORG_ID = gUser.ORG_ID
         frm.P_ORG_CODE = Format_Org(gUser.ORG_FULLCODE)
         frm.P_ORG_NAME = gUser.ORG_NAME
      End If
      
      Load frm
      frm.Show vbModal
      If Not frm.SelectCancel Then
         mClsOrg.ORG_ID = frm.P_ORG_ID_OUT
         mClsOrg.ORG_FULLCODE = Format_Org(frm.P_ORG_CODE_OUT)
         mClsOrg.ORG_NAME = frm.P_ORG_NAME_OUT
         mskOrg.text = mClsOrg.ORG_FULLCODE
         txtOrgName.text = mClsOrg.ORG_NAME
         
         m_F101_DATE = frm.g_F101_DATE
         m_F101_ID = frm.g_F101_ID
         txtF101.text = frm.g_F101_NO
         txtP101Date.text = m_F101_DATE
      End If
      Unload frm
      
      Set frm = Nothing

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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mClsOrg = New clsOrg
   
   If Not OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg, ONLY_CENTER_ORG) Then GoTo BEFORE_EXIT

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

Private Sub cmdFindSupplier_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS142
Dim sOrgCode As String
   Set frm = New frmACCS142
   
   frm.g_Org_ID = mClsOrg.ORG_ID
   Load frm
   frm.Show vbModal
   
   If frm.P_SELECTED Then
      txtSupplierCode.text = frm.P_SUPPLIER_CODE
      'txtSupplierCode.Tag = frm.P_SUPPLIER_ID
      s_SUPPLIER_ID = frm.P_SUPPLIER_ID
      txtSupplierName.text = frm.P_SUPPLIER_NAME
      mLock.UnlockUI
      If txtSupplierCode.Enabled Then txtSupplierCode.SetFocus
   End If
   
   Unload frm
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      If Not ValidateData Then GoTo BEFORE_EXIT
      If smode = edit Then
         If Not EditData Then GoTo BEFORE_EXIT
         
         Call ClearField
         If Not LoadGetF128 Then GoTo BEFORE_EXIT
         
         smode = Ready
         Call SetMode(Me, smode)
         Call SetLocalMode(smode)
         
      ElseIf smode = Add Then
         If Not InsertData Then GoTo BEFORE_EXIT
         
         Call ClearField
         If Not LoadGetF128 Then GoTo BEFORE_EXIT
         
         smode = Ready
         Call SetMode(Me, smode)
         Call SetLocalMode(smode)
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

Private Sub cmdSearchEX_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS106s
Dim sOrgCode As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

Set frm = New frmACCS106s

   frm.g_Org_ID = gUser.ORG_ID
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then

      m_F128_ID = frm.g_F128_ID
      Call LoadGetF128
      Call setEnable(False)
      Call SetMode(Me, Ready)
   End If
   
Unload frm
Set frm = Nothing
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub setEnable(Val As Boolean)
On Error GoTo ErrHandle

   mskOrg.Enabled = Val

   txtAmt.Enabled = Val
   mskDate.Enabled = Val
   txtF101.Enabled = Val

   cmdFind.Enabled = Val
   cmdCalen.Enabled = Val
   cmdFindSupplier.Enabled = Val
   txtF128.Enabled = Val
   txtVatRate.Enabled = Val
   txtFineAmt.Enabled = Val
   txtSupplierCode.Enabled = Val
   cboVatType.Enabled = Val
   cmdF101.Enabled = Val
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setEnable")
   Err.Raise gErrhandler.LastErrNo, "setEnable", gErrhandler.LastErrMsg
End Sub

Private Function LoadGetF128() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim strF101Id As String

   LoadGetF128 = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "F128_ID", m_F128_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_GetF128", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
  
   s_F128_ID = SASDGetValue(gSaSc, rcode, "F128_ID")
   s_Org_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   s_Org_Code = SASDGetValue(gSaSc, rcode, "ORG_CODE")
   s_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   strF101Id = SASDGetValue(gSaSc, rcode, "F101_ID")
   s_F101_NO = SASDGetValue(gSaSc, rcode, "F101_NO")
   s_F128_NO = SASDGetValue(gSaSc, rcode, "F128_NO")
   s_F128_DATE = SASDGetValue(gSaSc, rcode, "F128_DATE")
   s_TOTAL_AMT = SASDGetValue(gSaSc, rcode, "TOTAL_AMT")
   s_FINE_AMT = SASDGetValue(gSaSc, rcode, "FINE_AMT")
   s_SUPPLIER_ID = SASDGetValue(gSaSc, rcode, "SUPPLIER_ID")
   s_SUPPLIER_CODE = SASDGetValue(gSaSc, rcode, "SUPPLIER_CODE")
   s_SUPPLIER_NAME = SASDGetValue(gSaSc, rcode, "SUPPLIER_NAME")
   s_VAT_TYPE = SASDGetValue(gSaSc, rcode, "VAT_TYPE")
   s_VAT_RATE = SASDGetValue(gSaSc, rcode, "VAT_RATE")
   s_VAT_AMT = SASDGetValue(gSaSc, rcode, "VAT_AMT")
   s_TOTAL_AMT_NOVAT = SASDGetValue(gSaSc, rcode, "TOTAL_AMT_NOVAT")
   s_REMARK = SASDGetValue(gSaSc, rcode, "REMARK")
   s_DOC_STATUS = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   s_PAY_TYPE = SASDGetValue(gSaSc, rcode, "PAY_TYPE")
   s_CREATE_USER = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   s_CREATE_DATETIME = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   s_UPDATE_USER = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   s_UPDATE_DATETIME = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   mReserveBudgetYear = SASDGetValue(gSaSc, rcode, "RESV_BUDGET_YEAR")
   sF101Date = SASDGetValue(gSaSc, rcode, "F101_DATE")
   
   mskOrg.text = Format_Org(Unformat_Org(s_Org_Code))
   txtOrgName.text = s_ORG_NAME
   txtF101.text = s_F101_NO
   m_F101_ID = strF101Id
   txtP101Date.text = ThaiDate(sF101Date)
   txtF128.text = s_F128_NO
   mskDate.text = ThaiDate(s_F128_DATE)
   
   If s_VAT_TYPE = "V" Then
      cboVatType.listindex = 0
      txtAmt.text = Format_Number(Val(s_TOTAL_AMT_NOVAT) + Val(s_VAT_AMT), , , True)
   ElseIf s_VAT_TYPE = "E" Then
      cboVatType.listindex = 1
      txtAmt.text = Format_Number(s_TOTAL_AMT_NOVAT)
   ElseIf s_VAT_TYPE = "N" Then
      cboVatType.listindex = 2
      txtAmt.text = Format_Number(s_TOTAL_AMT)
   End If
   
   txtTotalAmt.text = Format_Number(s_TOTAL_AMT)
   
   txtAmt_NoVat.text = Format_Number(s_TOTAL_AMT_NOVAT)
   txtVatRate.text = s_VAT_RATE
   txtVat.text = s_VAT_AMT
   txtFineAmt.text = Format_Number(s_FINE_AMT)
   txtSupplierCode.text = s_SUPPLIER_CODE
   txtSupplierName.text = s_SUPPLIER_NAME
   txtRemark.text = s_REMARK

   txtCreateUser.text = s_CREATE_USER
   txtCreateDate.text = ThaiDate(s_CREATE_DATETIME)
   txtUpdateUser.text = s_UPDATE_USER
   txtUpdateDate.text = ThaiDate(s_UPDATE_DATETIME)
   
   If s_PAY_TYPE = CONST_PAY_TYPE_N Then chkPayType.value = enum_Chkbox.UN_CHECK
   If s_PAY_TYPE = CONST_PAY_TYPE_P Then chkPayType.value = enum_Chkbox.CHECK
   
   LoadGetF128 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetF128")
   Err.Raise gErrhandler.LastErrNo, "LoadGetF128", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

   EditData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_ID", m_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_ID", s_F128_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_NO", Trim$(txtF128.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_DATE", DateDMY2YMD(Trim$(mskDate.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BG_YEAR", modUtil.GetBudgetYear(mskDate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_ID", s_SUPPLIER_ID) Then GoTo BEFORE_EXIT
   
   If cboVatType.listindex = 0 Then s_VAT_TYPE = "V"
   If cboVatType.listindex = 1 Then s_VAT_TYPE = "E"
   If cboVatType.listindex = 2 Then s_VAT_TYPE = "N"

   If Not SASDAddVar(gSaSc, pSASD, "VAT_TYPE", s_VAT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FINE_AMT", UnFormat_Number(Trim$(txtFineAmt.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_NOVAT", UnFormat_Number(Trim$(txtAmt_NoVat.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "VAT_RATE", Trim$(txtVatRate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "VAT_AMT", UnFormat_Number(Trim$(txtVat.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(Trim$(txtTotalAmt.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If chkPayType.value = enum_Chkbox.UN_CHECK Then s_PAY_TYPE = CONST_PAY_TYPE_N
   If chkPayType.value = enum_Chkbox.CHECK Then s_PAY_TYPE = CONST_PAY_TYPE_P
   
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", s_PAY_TYPE) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A1_UpdF128", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   EditData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

   InsertData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_ID", m_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_DATE", DateDMY2YMD(Trim$(mskDate.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_NO", Trim$(txtF128.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BG_YEAR", modUtil.GetBudgetYear(mskDate.text)) Then GoTo BEFORE_EXIT
   
   If cboVatType.listindex = 0 Then s_VAT_TYPE = "V"
   If cboVatType.listindex = 1 Then s_VAT_TYPE = "E"
   If cboVatType.listindex = 2 Then s_VAT_TYPE = "N"

   If Not SASDAddVar(gSaSc, pSASD, "VAT_TYPE", s_VAT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FINE_AMT", UnFormat_Number(Trim$(txtFineAmt.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_NOVAT", UnFormat_Number(Trim$(txtAmt_NoVat.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "VAT_RATE", Trim$(txtVatRate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "VAT_AMT", UnFormat_Number(Trim$(txtVat.text))) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(Trim$(txtTotalAmt.text))) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_ID", s_SUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT

   If chkPayType.value = enum_Chkbox.UN_CHECK Then s_PAY_TYPE = CONST_PAY_TYPE_N
   If chkPayType.value = enum_Chkbox.CHECK Then s_PAY_TYPE = CONST_PAY_TYPE_P
   
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", s_PAY_TYPE) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_InsF128", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   m_F128_ID = SASDGetValue(gSaSc, rcode, "F128_ID")
 
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

   DeleteData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F128_ID", s_F128_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A1_DelF128", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         mskOrg.Enabled = False
         cmdFind.Enabled = False
         
         txtF101.Enabled = False
         cmdF101.Enabled = False
         
         txtF128.Enabled = False
         
         mskDate.Enabled = False
         cmdCalen.Enabled = False
         
         cboVatType.Enabled = False
         txtVatRate.Enabled = False
         
         txtAmt.Enabled = False
         txtFineAmt.Enabled = False
         
         txtSupplierCode.Enabled = False
         cmdFindSupplier.Enabled = False
         
         txtRemark.Enabled = False
         
         chkPayType.Enabled = False
         
         If mFromDebit Then
            cmdSearchEX.Visible = False: cmdSearchEX.Enabled = False
         Else
            cmdSearchEX.Visible = True: cmdSearchEX.Enabled = cBoolTag(cmdSearchEX.tag)
         End If
         
      Case Ready
         mskOrg.Enabled = False
         cmdFind.Enabled = False
         
         txtF101.Enabled = False
         cmdF101.Enabled = False
         
         txtF128.Enabled = False
         
         mskDate.Enabled = False
         cmdCalen.Enabled = False
         
         cboVatType.Enabled = False
         txtVatRate.Enabled = False
         
         txtAmt.Enabled = False
         txtFineAmt.Enabled = False
         
         txtSupplierCode.Enabled = False
         cmdFindSupplier.Enabled = False
         
         txtRemark.Enabled = False
         
         chkPayType.Enabled = False
         
         If mFromDebit Then
            cmdAdd.Visible = False: cmdAdd.Enabled = False
            cmdSearchEX.Visible = False: cmdSearchEX.Enabled = False
         Else
            cmdAdd.Visible = True: cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdSearchEX.Visible = True: cmdSearchEX.Enabled = cBoolTag(cmdSearchEX.tag)
         End If
      Case Add
         If gUser.ORG_CENTER = "Y" Then
            mskOrg.Enabled = True
            cmdFind.Enabled = True
         Else
            mskOrg.Enabled = False
            cmdFind.Enabled = False
         End If
         
         txtF101.Enabled = True
         cmdF101.Enabled = True
         
         txtF128.Enabled = True
         
         mskDate.Enabled = True
         cmdCalen.Enabled = True
         
         cboVatType.Enabled = True
         txtVatRate.Enabled = True
         
         txtAmt.Enabled = True
         'txtFineAmt.Enabled = True
         
         txtSupplierCode.Enabled = True
         cmdFindSupplier.Enabled = True
         
         txtRemark.Enabled = True
         
         chkPayType.Enabled = True
         
         cmdSearchEX.Visible = False: cmdSearchEX.Enabled = False
      Case edit
'         If gUser.ORG_CENTER = "Y" And mClsOrg.ORG_ID = gUser.ORG_ID Then
'            mskOrg.Enabled = True
'            cmdFind.Enabled = True
'         Else
'            mskOrg.Enabled = False
'            cmdFind.Enabled = False
'         End If
'
'         txtF101.Enabled = True
'         cmdF101.Enabled = True
         
         mskOrg.Enabled = False
         cmdFind.Enabled = False
         
         txtF101.Enabled = False
         cmdF101.Enabled = False
         
         txtF128.Enabled = True
         
         mskDate.Enabled = True
         cmdCalen.Enabled = True
         
         cboVatType.Enabled = True
         txtVatRate.Enabled = True
         
         txtAmt.Enabled = True
         
         If Not CBool(chkPayType.value) Then
            txtFineAmt.Enabled = True
         End If
         
         txtSupplierCode.Enabled = True
         cmdFindSupplier.Enabled = True
         
         txtRemark.Enabled = True
         
         chkPayType.Enabled = True
         
         cmdSearchEX.Visible = False: cmdSearchEX.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
   If mBlnFirstActive Then
      If mFromDebit Then
         smode = Add
         
         Call SetMode(Me, smode)
         Call SetLocalMode(smode)
         
         Call setEnable(True)
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtF101.SetFocus
         
         If gUser.ORG_CENTER <> "Y" Then
            mskOrg.Enabled = False
            txtOrgName.Enabled = False
            cmdFind.Enabled = False
         End If
      End If
   End If
  
  mBlnFirstActive = False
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg

   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD" '& IIf(mFromDebit, "-", "")
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearchEX.tag = "SEARCH"
   cmdSave.tag = "SAVE"

   mBlnFirstActive = True

   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   
   smode = Initial
   Call SetMode(Me, smode)
   Call SetLocalMode(smode)
   
   mClsOrg.ORG_ID = gUser.ORG_ID
   mClsOrg.ORG_FULLCODE = Format_Org(gUser.ORG_FULLCODE)
   mClsOrg.ORG_NAME = gUser.ORG_NAME
   mskOrg.text = mClsOrg.ORG_FULLCODE
   txtOrgName.text = mClsOrg.ORG_NAME
   
   cboVatType.Clear
   cboVatType.AddItem "อยู่ในระบบ VAT ราคารวม VAT"
   cboVatType.AddItem "อยู่ในระบบ VAT ราคาไม่รวม VAT"
   cboVatType.AddItem "ไม่อยู่ในระบบ VAT"
   
   cboVatType.listindex = 0
   txtAmt_NoVat.Enabled = False
   txtVat.Enabled = False
   Call setEnable(False)
   
   Call OnPayTypeChange
   txtFineAmt.Enabled = False
   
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS106 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField(Optional ByVal DefaultUserOrg As Boolean = False)
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" Then
            obj.text = ""
      End If
   Next
   
   mskDate.text = gConstMskDate
   cboVatType.listindex = 0
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
      
   If DefaultUserOrg Then
      Call SetDefaultUserOrg(mskOrg, txtOrgName, mClsOrg)
   End If
      
   chkPayType.value = vbUnchecked
   Call OnPayTypeChange
      
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If mskOrg.text <> gConstOrgAddressFormat Then
      If gUser.ORG_CENTER = "Y" Then
         If Not GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG, False) Then
            Call MsgBox("สามารถทำรายการได้เฉพาะหน่วยงานส่วนกลางเท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg.Enabled Then
               mskOrg.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Else
         If Not GetOrg_Acc(mClsOrg, mskOrg, ONLY_NOT_CENTER_ORG, False) Then
            Call MsgBox("สามารถทำรายการได้เฉพาะหน่วยงานส่วนภูมิภาคเท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg.Enabled Then
               mskOrg.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      txtOrgName.text = mClsOrg.ORG_NAME
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, " หน่วยงาน "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible = True And mskOrg.Enabled = True Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtF101.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblF101.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF101.Enabled = True Then txtF101.SetFocus
      GoTo BEFORE_EXIT
   ElseIf smode = Add Then
      If Not LoadGetF101 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblF101.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtF101.Enabled = True Then txtF101.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtF128.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblF128.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF128.Enabled = True Then txtF128.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate.text, True, , lblDate.Caption) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   If DateCompare(m_F101_DATE, mskDate.text) < 0 Then
      Call GetResMsg(0, "วันที่ พ.1-28 ต้องไม่น้อยกว่าวันที่วันที่ พ.1-01 (" & m_F101_DATE & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate.Enabled And mskDate.Visible Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtVatRate.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อัตราภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtVatRate.Enabled = True Then txtVatRate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Format_Number(txtAmt.text) = "0.00" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAmt.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAmt.Enabled = True Then txtAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtFineAmt.text = "" And chkPayType.value = vbUnchecked Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFine.Caption & " ถ้าไม่มีค่าปรับให้ระบุเป็น 0"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFineAmt.Enabled = True Then txtFineAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Val(UnFormat_Number(txtTotalAmt.text)) < Val(UnFormat_Number(txtFineAmt.text)) Then
      Call GetResMsg(0, "ข้อมูล" & lblFine.Caption & "มากกว่าราคารวม", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFineAmt.Enabled = True Then txtFineAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not txtSupplierCode.text = "" Then
      If Not LoadGetPayee Then
         mLock.UnlockUI
         If txtSupplierCode.Visible And txtSupplierCode.Enabled Then
            txtSupplierCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtSupplierCode.text = "" Or s_SUPPLIER_ID = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSupplier.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtSupplierCode.Enabled = True Then txtSupplierCode.SetFocus
      GoTo BEFORE_EXIT
   End If
      
ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName.text = ""
   txtSupplierCode.text = ""
   s_SUPPLIER_ID = ""
   txtSupplierName.text = ""
   txtF101.text = ""
   m_F101_ID = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      If Not GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG, False) Then
         Call MsgBox("สามารถทำรายการได้เฉพาะหน่วยงานส่วนกลางเท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskOrg.Enabled Then
            mskOrg.SetFocus
         End If
      Else
         txtOrgName.text = mClsOrg.ORG_NAME
         mskOrg.text = mClsOrg.ORG_FULLCODE
      End If
      
   End If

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

Private Sub txtAmt_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If cboVatType.listindex = 0 Then
      txtAmt_NoVat.text = Format_Number(str$(Val(UnFormat_Number(txtAmt.text)) * 100 / (100 + Val(txtVatRate.text))), , , True)
      txtVat.text = Format_Number(UnFormat_Number(txtAmt.text) - UnFormat_Number(txtAmt_NoVat.text), , , True)
      txtTotalAmt.text = Format_Number(Val(UnFormat_Number(txtAmt_NoVat.text)) + Val(UnFormat_Number(txtVat.text)), , , True)
   
   ElseIf cboVatType.listindex = 1 Then
      txtAmt_NoVat.text = Format_Number(Val(UnFormat_Number(txtAmt.text)))
      txtVat.text = Format_Number(str$(Val(UnFormat_Number(txtAmt.text)) * Val(txtVatRate.text) / 100), , , True)
      txtTotalAmt.text = Format_Number(Val(UnFormat_Number(txtAmt_NoVat.text)) + Val(UnFormat_Number(txtVat.text)), , , True)
   
   ElseIf cboVatType.listindex = 2 Then
      txtAmt_NoVat.text = Format_Number(Val(UnFormat_Number(txtAmt.text)))
      txtVat.text = 0
      txtTotalAmt.text = Format_Number(Val(UnFormat_Number(txtAmt.text)))
   
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmt_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If txtF101.text = "" Then
       txtP101Date.text = ""
      Call GetResMsg(0, GetMsg(Missing_Data, lblF101.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF101.Visible And txtF101.Enabled Then
         txtF101.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If LoadGetF101 Then GoTo BEFORE_EXIT
   Call GetResMsg(0, "ไม่พบข้อมูล พ.1-01", , vbInformation, MSG_TITLE_INFORMATION)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_KeyPress")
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

   s_SUPPLIER_ID = ""
   txtSupplierName.text = ""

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   
   If txtSupplierCode.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSupplier.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtSupplierCode.Visible And txtSupplierCode.Enabled Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSupplierCode.text, "รหัสผู้ขาย", 4, 4, True, False) Then
      mLock.UnlockUI
      If txtSupplierCode.Visible And txtSupplierCode.Enabled Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadGetPayee Then
      s_SUPPLIER_ID = ""
      txtSupplierName.text = ""
      mLock.UnlockUI
      If txtSupplierCode.Visible And txtSupplierCode.Enabled Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub txtVatRate_Change()
On Error GoTo ErrHandle

   If cboVatType.listindex = "0" Then
      txtAmt_NoVat.text = Format_Number(str$(Val(UnFormat_Number(txtAmt.text)) * 100 / (100 + Val(txtVatRate.text))), , , True)
      txtVat.text = Format_Number(UnFormat_Number(txtAmt.text) - UnFormat_Number(txtAmt_NoVat.text), , , True)
      txtTotalAmt.text = Format_Number(Val(UnFormat_Number(txtAmt_NoVat.text)) + Val(UnFormat_Number(txtVat.text)), , , True)

   ElseIf cboVatType.listindex = "1" Then
      txtAmt_NoVat.text = Format_Number(Val(UnFormat_Number(txtAmt.text)))
      txtVat.text = Format_Number(str$(Val(UnFormat_Number(txtAmt.text)) * Val(txtVatRate.text) / 100), , , True)
      txtTotalAmt.text = Format_Number(Val(UnFormat_Number(txtAmt_NoVat.text)) + Val(UnFormat_Number(txtVat.text)), , , True)
   
   ElseIf cboVatType.listindex = "2" Then
      txtAmt_NoVat.text = Format_Number(Val(UnFormat_Number(txtAmt.text)))
      txtVat.text = 0
      txtTotalAmt.text = Format_Number(Val(UnFormat_Number(txtAmt.text)))
   
   End If
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVatRate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadGetF101() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim sDocStatus As String
Dim sRsDocStatus As String

   LoadGetF101 = False

   sDocStatus = FLAG_Y
   sRsDocStatus = FLAG_N
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", Trim$(txtF101.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", sDocStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RS_DOC_STATUS", sRsDocStatus) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_GetF101", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
  
   m_F101_ID = SASDGetValue(gSaSc, rcode, "F101_ID")
   mClsOrg.ORG_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   m_F101_DATE = ThaiDate(SASDGetValue(gSaSc, rcode, "F101_DATE"))
   txtP101Date.text = m_F101_DATE
   m_RESERVE_ID = SASDGetValue(gSaSc, rcode, "RESERVE_ID")
   
   LoadGetF101 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadGetPayee() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData() As String
Dim sServiceName As String
Dim i As Long
Dim cls As clsPipeData

LoadGetPayee = False

   sServiceName = "A1_LstSupplier"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE", Trim$(txtSupplierCode.text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(COL.C_ID, "SUPPLIER_ID")
   Call cls.SetValue(COL.C_CUS_CODE, "SUPPLIER_CODE")
   Call cls.SetValue(COL.C_CUS_NAME, "SUPPLIER_NAME")
      
   s_SUPPLIER_ID = cls.GetValue(COL.C_ID)
   txtSupplierCode.text = cls.GetValue(COL.C_CUS_CODE)
   txtSupplierName.text = cls.GetValue(COL.C_CUS_NAME)

   mLock.UnlockUI
   If txtSupplierCode.Enabled Then txtSupplierCode.SetFocus

LoadGetPayee = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetPayee")
   Err.Raise gErrhandler.LastErrNo, "LoadGetPayee", gErrhandler.LastErrMsg
End Function
