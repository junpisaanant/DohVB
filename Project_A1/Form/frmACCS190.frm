VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS190 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ACCS190"
   ClientHeight    =   7785
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12375
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   ScaleHeight     =   7785
   ScaleWidth      =   12375
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Visible         =   0   'False
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   7080
      TabIndex        =   64
      Top             =   6740
      Width           =   1875
   End
   Begin VB.CommandButton cmdSendCenter 
      Caption         =   "ส่งส่วนกลาง"
      Height          =   375
      Left            =   5520
      TabIndex        =   62
      Top             =   6740
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   18
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2740
      TabIndex        =   16
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   17
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1360
      TabIndex        =   15
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   14
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   20
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   19
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   21
      Top             =   -90
      Width           =   11715
      Begin EMS.ComboSelect cboName 
         Height          =   315
         Left            =   1770
         TabIndex        =   51
         Top             =   1755
         Width           =   4005
         _ExtentX        =   7064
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
      Begin EMS.SmartTextBox txtTotalReturnAmt 
         Height          =   315
         Left            =   9975
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   3945
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   556
         Alignment       =   1
         NoChange        =   -1  'True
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
      Begin EMS.SmartTextBox txtTotalDebitAmt 
         Height          =   315
         Left            =   8260
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   3945
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   556
         Alignment       =   1
         NoChange        =   -1  'True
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
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   2970
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   600
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskReturnDate 
         Height          =   315
         Left            =   1770
         TabIndex        =   4
         Top             =   600
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRefDocNo 
         Height          =   315
         Left            =   1770
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   990
         Width           =   1875
         _ExtentX        =   3307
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
      Begin VB.CommandButton cmdFindRefDocNo 
         Caption         =   "..."
         Height          =   315
         Left            =   3690
         TabIndex        =   8
         Top             =   990
         Width           =   375
      End
      Begin VB.OptionButton optF128 
         BackColor       =   &H00FFFFFF&
         Caption         =   "พ.1-28"
         Height          =   285
         Left            =   8280
         TabIndex        =   37
         Top             =   615
         Width           =   945
      End
      Begin VB.OptionButton optPV 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบสำคัญจ่าย"
         Height          =   285
         Left            =   6900
         TabIndex        =   6
         Top             =   615
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   6280
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   225
         Width           =   375
      End
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         Left            =   2130
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   225
         Width           =   1215
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   26
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   27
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
            Left            =   3480
            TabIndex        =   28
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
            TabIndex        =   29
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
            TabIndex        =   30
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
            TabIndex        =   34
            Top             =   90
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   33
            Top             =   90
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   32
            Top             =   90
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   31
            Top             =   90
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1710
         Left            =   120
         TabIndex        =   10
         Top             =   2160
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   3016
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
         FormatStyle(1)  =   "frmACCS190.frx":0000
         FormatStyle(2)  =   "frmACCS190.frx":015C
         FormatStyle(3)  =   "frmACCS190.frx":020C
         FormatStyle(4)  =   "frmACCS190.frx":02C0
         FormatStyle(5)  =   "frmACCS190.frx":0398
         FormatStyle(6)  =   "frmACCS190.frx":0450
         FormatStyle(7)  =   "frmACCS190.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS190.frx":0550
      End
      Begin EMS.SmartTextBox txtDocAmt 
         Height          =   315
         Left            =   5535
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   990
         Width           =   1575
         _ExtentX        =   2778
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   6700
         TabIndex        =   3
         Top             =   225
         Width           =   4680
         _ExtentX        =   8255
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   5535
         TabIndex        =   1
         Top             =   225
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   2025
         Left            =   120
         TabIndex        =   22
         Top             =   4230
         Width           =   11535
         Begin EMS.SmartTextBox txtDebitAmt 
            Height          =   315
            Left            =   2310
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   900
            Width           =   1815
            _ExtentX        =   3201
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
         Begin EMS.SmartTextBox txtReturnAmt 
            Height          =   315
            Left            =   2310
            TabIndex        =   12
            Top             =   1260
            Width           =   1815
            _ExtentX        =   3201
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
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Left            =   2310
            TabIndex        =   11
            Top             =   180
            Width           =   960
            _ExtentX        =   1693
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Left            =   3300
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   180
            Width           =   6300
            _ExtentX        =   11113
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
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   13
            Top             =   180
            Visible         =   0   'False
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtExpenseName 
            Height          =   315
            Left            =   2310
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   540
            Width           =   4125
            _ExtentX        =   7276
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
         Begin EMS.SmartTextBox txtExpBudgetType 
            Height          =   315
            Left            =   8025
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   540
            Width           =   1575
            _ExtentX        =   2778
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
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายการค่าใช้จ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1050
            TabIndex        =   49
            Top             =   600
            Width           =   1185
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6640
            TabIndex        =   48
            Top             =   600
            Width           =   1320
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1605
            TabIndex        =   42
            Top             =   210
            Width           =   630
         End
         Begin VB.Label lblPayAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ต้องการโอนคืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   315
            TabIndex        =   25
            Top             =   1320
            Width           =   1920
         End
         Begin VB.Label lblDebitAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่หักงบไว้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   795
            TabIndex        =   24
            Top             =   960
            Width           =   1440
         End
      End
      Begin EMS.SmartTextBox txtReqPayAmt 
         Height          =   315
         Left            =   5535
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   1350
         Width           =   1575
         _ExtentX        =   2778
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
      Begin EMS.SmartTextBox txtReqNo 
         Height          =   315
         Left            =   1770
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   1380
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtRemainAmt 
         Height          =   315
         Left            =   8820
         TabIndex        =   56
         TabStop         =   0   'False
         Top             =   1350
         Width           =   1575
         _ExtentX        =   2778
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
      Begin EMS.SmartTextBox txtRecPos 
         Height          =   315
         Left            =   7305
         TabIndex        =   58
         Top             =   1755
         Width           =   4110
         _ExtentX        =   7250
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
      Begin EMS.SmartTextBox txtGFMISNo 
         Height          =   315
         Left            =   5535
         TabIndex        =   60
         Top             =   600
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         Alignment       =   2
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
      Begin VB.Label lblStage 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ: "
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   10830
         TabIndex        =   63
         Top             =   960
         Width           =   555
      End
      Begin VB.Label lblGFMISNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่อ้างอิงตามระบบ GFMIS"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3480
         TabIndex        =   61
         Top             =   660
         Width           =   1965
      End
      Begin VB.Label lblRecPos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่งผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6090
         TabIndex        =   59
         Top             =   1815
         Width           =   1140
      End
      Begin VB.Label lblRemain 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินค้างจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7440
         TabIndex        =   57
         Top             =   1410
         Width           =   1290
      End
      Begin VB.Label lblReqNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ฎีกาที่เบิกจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   390
         TabIndex        =   55
         Top             =   1440
         Width           =   1305
      End
      Begin VB.Label lblReqPayAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินจ่ายจริง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4155
         TabIndex        =   53
         Top             =   1410
         Width           =   1290
      End
      Begin VB.Label lblName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   960
         TabIndex        =   50
         Top             =   1815
         Width           =   735
      End
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7410
         TabIndex        =   44
         Top             =   3990
         Width           =   735
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4635
         TabIndex        =   40
         Top             =   285
         Width           =   810
      End
      Begin VB.Label lblDocType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบสำคัญจ่าย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   465
         TabIndex        =   39
         Top             =   1050
         Width           =   1230
      End
      Begin VB.Label lblAmount 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4680
         TabIndex        =   38
         Top             =   1050
         Width           =   765
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่บันทึกโอนเงิน"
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
         Left            =   390
         TabIndex        =   36
         Top             =   660
         Width           =   1305
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ค่าใช้จ่ายของปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   285
         TabIndex        =   35
         Top             =   285
         Width           =   1770
      End
   End
End
Attribute VB_Name = "frmACCS190"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS190"
Private Const SCREEN_ID = "ACCS190"
Private Const TITLE_NAME = "โอนเงินเหลือจ่ายกลับส่วนกลาง (กรณีเงินเหลือจากการเบิกจ่ายข้ามปี)"

Public Event UnloadForm()

Private Enum COL
    C_EXP_ID = 0
    C_EXP_D_ID
    C_ACC_ID
    C_ACC_CODE
    C_ACC_NAME
    C_BUDGET_TYPE
    C_EXP_NAME
    C_DEBIT_AMT
    C_RETURN_AMT
    C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArrayDefault As CgrdArray
Private mCOrg As clsOrg

Private mReturnComID As String
Private mRefDocID As String
Private mRefDocNo As String
Private mRefDocDate As String
Private mDocReqType As String
Private mE11_128_1_ID As String
Private mDataOpt As String
Private mCurrentBudgetYear As String
Private mDebitDate As String
Private mGFMISNo As String
Private mDocAmt As String
Private mReqID As String
Private mReqNo As String
Private mReqPayAmt As String
Private mRemainAmt As String
Private mRecName As String
Private mRecPos As String
Private mPayEE As String
Private mTotalReturnAmt As String
Private mACCBudgetYear As String
Private mStage As String
Private mReceiveFlag As String
Private mJournalId As String

Private mCAccJournal As clsAccJournal

Private MasterMode As Enum_ScrMode
Private DetailMode As Enum_ScrMode

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArrayDefault = New CgrdArray
Set mCArray = New CgrdArray

Dim ShowID As Boolean

   ShowID = False
   
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ACC_ID", 10, jgexAlignCenter, , , ShowID)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXP_ID", 10, jgexAlignCenter, , , ShowID)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXP_D_ID", 10, jgexAlignCenter, , , ShowID)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชี", 50, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงบประมาณ", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่หักงบไว้", 30, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ต้องการโอนคืน", 40, jgexAlignRight)

   m_TotalWidth = 200 + IIf(ShowID, 3, 0)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArrayDefault.init(COL.C_COUNT)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function GetDataByDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData() As String
Dim sServiceName As String
Dim i As Long
Dim cls As clsPipeData

Dim sBudgetYear As String
Dim sOrgID As String

   GetDataByDoc = False

   mCArrayDefault.Clear

   sServiceName = "A1_LstForReturnCompound"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   sBudgetYear = cboBudgetYear.text
   sOrgID = mCOrg.ORG_ID
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "G") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATA_OPTION", mDataOpt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_ID", mRefDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_REQ_TYPE", mDocReqType) Then GoTo BEFORE_EXIT
   If mDocReqType = "E" Or mDocReqType = "F" Then
      If Not SASDAddVar(gSaSc, pSASD, "E11_F128_1_ID", mE11_128_1_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mDataOpt = SASDGetValue(gSaSc, rcode, "REF_TYPE")
   mRefDocNo = SASDGetValue(gSaSc, rcode, "DOC_NO")
   mRefDocDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   mPayEE = SASDGetValue(gSaSc, rcode, "PAYEE")
   mDocAmt = SASDGetValue(gSaSc, rcode, "DOC_AMT")
   mReqPayAmt = SASDGetValue(gSaSc, rcode, "PAY_AMT")
   mRemainAmt = SASDGetValue(gSaSc, rcode, "REMAIN_AMT")
   mReqID = SASDGetValue(gSaSc, rcode, "REQ_ID")
   mReqNo = SASDGetValue(gSaSc, rcode, "REQ_NO")
   
   Call FillHeaderData
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(COL.C_EXP_D_ID, "EXP_D_ID")
   Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL.C_DEBIT_AMT, "DEBIT_AMT")
   
   ReDim pData(COL.C_COUNT) As String
   For i = 0 To Rowcount - 1
      pData(COL.C_EXP_ID) = cls.GetValue(COL.C_EXP_ID)
      pData(COL.C_EXP_D_ID) = cls.GetValue(COL.C_EXP_D_ID)
      pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
      pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      pData(COL.C_EXP_NAME) = cls.GetValue(COL.C_EXP_NAME)
      pData(COL.C_DEBIT_AMT) = Format_Number(cls.GetValue(COL.C_DEBIT_AMT))
      pData(COL.C_RETURN_AMT) = Format_Number("0.00")
      
      mCArrayDefault.Add pData
   Next i

   GetDataByDoc = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataByDoc")
   Err.Raise gErrhandler.LastErrNo, "GetDataByDoc", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim pData() As String
   Dim i As Long
   Dim Rowcount As Long
   Dim sServiceName As String
   Dim cls As clsPipeData
   
   Dim sPV_ID As String
   Dim sF128_ID As String
   Dim sE6_F128_ID As String
   Dim sE10_F128_ID As String
   Dim sE11_F128_1_ID As String
   Dim sE11_F128_ID As String
   Dim sE11_F109_ID As String

   GetData = False
   
   mCArrayDefault.Clear

   sServiceName = "A1_GetReturnCompound"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "RETURN_COM_ID", mReturnComID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mReturnComID = SASDGetValue(gSaSc, lngSout, "RETURN_COM_ID")
   If Not GetOrgById(mCOrg, SASDGetValue(gSaSc, lngSout, "ORG_ID"), ALL_ORG) Then GoTo BEFORE_EXIT
   mCurrentBudgetYear = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   mDebitDate = SASDGetValue(gSaSc, lngSout, "RETURN_DATE")
   mGFMISNo = SASDGetValue(gSaSc, lngSout, "GFMIS_NO")
   mDataOpt = SASDGetValue(gSaSc, lngSout, "REF_TYPE")
   mRefDocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   mRefDocDate = SASDGetValue(gSaSc, lngSout, "DOC_DATE")
   mDocAmt = SASDGetValue(gSaSc, lngSout, "DOC_AMT")
   mReqID = SASDGetValue(gSaSc, lngSout, "REQ_ID")
   mReqNo = SASDGetValue(gSaSc, lngSout, "REQ_NO")
   mReqPayAmt = SASDGetValue(gSaSc, lngSout, "PAY_AMT")
   mRemainAmt = SASDGetValue(gSaSc, lngSout, "REMAIN_AMT")
   mRecName = SASDGetValue(gSaSc, lngSout, "RECORDER_NAME")
   mRecPos = SASDGetValue(gSaSc, lngSout, "RECORDER_POS")
   mTotalReturnAmt = SASDGetValue(gSaSc, lngSout, "TOT_RETURN_AMT")
   mACCBudgetYear = SASDGetValue(gSaSc, lngSout, "JR_BUDGET_YEAR")
   mStage = SASDGetValue(gSaSc, lngSout, "STAGE")
   mReceiveFlag = SASDGetValue(gSaSc, lngSout, "RECEIVE_FLAG")
   
   sPV_ID = SASDGetValue(gSaSc, lngSout, "PV_ID")
   sF128_ID = SASDGetValue(gSaSc, lngSout, "F128_ID")
   sE6_F128_ID = SASDGetValue(gSaSc, lngSout, "E6_F128_ID")
   sE10_F128_ID = SASDGetValue(gSaSc, lngSout, "E10_F128_ID")
   sE11_F128_1_ID = SASDGetValue(gSaSc, lngSout, "E11_F128_1_ID")
   sE11_F128_ID = SASDGetValue(gSaSc, lngSout, "E11_F128_ID")
   sE11_F109_ID = SASDGetValue(gSaSc, lngSout, "E11_F109_ID")
   If sPV_ID <> "" Then
      mRefDocID = sPV_ID
      mDocReqType = "A"
   ElseIf sF128_ID <> "" Then
      mRefDocID = sF128_ID
      mDocReqType = "B"
   ElseIf sE6_F128_ID <> "" Then
      mRefDocID = sE6_F128_ID
      mDocReqType = "C"
   ElseIf sE10_F128_ID <> "" Then
      mRefDocID = sE10_F128_ID
      mDocReqType = "D"
   ElseIf sE11_F128_ID <> "" Then
      mRefDocID = sE11_F128_ID
      mE11_128_1_ID = sE11_F128_1_ID
      mDocReqType = "E"
   Else
      mRefDocID = sE11_F109_ID
      mDocReqType = "F"
   End If
   
   txtCreateUser.text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   Rowcount = val(SASDGetValue(gSaSc, lngSout, "D_ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, lngSout)
   Call cls.SetValue(COL.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(COL.C_EXP_D_ID, "EXP_D_ID")
   Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL.C_DEBIT_AMT, "DEBIT_AMT")
   Call cls.SetValue(COL.C_RETURN_AMT, "RETURN_AMT ")
   
   ReDim pData(COL.C_COUNT) As String
   For i = 0 To Rowcount - 1
      pData(COL.C_EXP_ID) = cls.GetValue(COL.C_EXP_ID)
      pData(COL.C_EXP_D_ID) = cls.GetValue(COL.C_EXP_D_ID)
      pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
      pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      pData(COL.C_EXP_NAME) = cls.GetValue(COL.C_EXP_NAME)
      pData(COL.C_DEBIT_AMT) = Format_Number(cls.GetValue(COL.C_DEBIT_AMT))
      pData(COL.C_RETURN_AMT) = Format_Number(cls.GetValue(COL.C_RETURN_AMT))
      
      mCArrayDefault.Add pData
   Next i

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function DeleteToDB() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String
DeleteToDB = False

   sServiceName = "A1_DelReturnCompound"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "RETURN_COM_ID", mReturnComID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", txtRefDocNo.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
     
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   DeleteToDB = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteToDB")
   Err.Raise gErrhandler.LastErrNo, "DeleteToDB", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim dblTotalPayAmt As Double
Dim dblRemainDocAmt As Double
Dim blnRequire As Boolean
Dim chkDateStr As String
   ValidateData = False

   If cboBudgetYear.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If mskOrgCode.text <> gConstOrgAddressFormat Then
      If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
      txtOrgName.text = mCOrg.Org_Name
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, " หน่วยงาน "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskReturnDate.text, lblDocDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskReturnDate.Visible = True And mskReturnDate.Enabled = True Then
         mskReturnDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtGFMISNo.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblGFMISNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtGFMISNo.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If txtRefDocNo.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRefDocNo.Visible = True And txtRefDocNo.Enabled = True Then
         txtRefDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If cboName.text = "" Then
      MsgBox GetMsg(Missing_Data, lblName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboName.Visible And cboName.Enabled Then
         cboName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtRecPos.text = "" Then
      MsgBox GetMsg(Missing_Data, lblRecPos.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRecPos.Visible And txtRecPos.Enabled Then
         txtRecPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
  
   If grdData.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, " รายการโอนเงินคืน "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   dblTotalPayAmt = CDbl(Unformat_Money(txtTotalReturnAmt.text))
   dblRemainDocAmt = CDbl(Unformat_Money(txtRemainAmt.text))
   If MasterMode = Add Then
      If dblTotalPayAmt <= 0 Then
         Call GetResMsg(0, "ผลรวมของจำนวนเงินที่ต้องการโอนคืน ต้องมากกว่าศูนย์", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
   End If
   
   If (MasterMode = Add Or MasterMode = edit) Then
        If dblTotalPayAmt > dblRemainDocAmt Then
           MsgBox "ผลรวมของจำนวนเงินที่ต้องการโอนคืน ต้องไม่มากกว่า " & lblRemain.Caption, vbExclamation, MSG_TITLE_EXCLAMATION
           mLock.UnlockUI
           GoTo BEFORE_EXIT
        End If
   End If
   
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   Call cls.AddCombo(cboName)
   
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub CalculateTotalAmt()
On Error GoTo ErrHandle
Dim TotalReserve As Double
Dim TotalPay As Double
Dim i As Integer

   For i = 1 To mCArray.ItemCount
      TotalReserve = TotalReserve + UnFormat_Number(mCArray(i, COL.C_DEBIT_AMT))
      TotalPay = TotalPay + UnFormat_Number(mCArray(i, COL.C_RETURN_AMT))
   Next i
   
   If grdData.ItemCount > 0 Then
      txtTotalDebitAmt.text = Format_Number(TotalReserve)
      txtTotalReturnAmt.text = Format_Number(TotalPay)
   Else
      txtTotalDebitAmt.text = ""
      txtTotalReturnAmt.text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotalAmt")
   Err.Raise gErrhandler.LastErrNo, "CalculateTotalAmt", gErrhandler.LastErrMsg
End Sub

Private Sub ClearHeader(Optional ByVal DefaultUserOrg As Boolean = True)
On Error GoTo ErrHandle

   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If
      
   Set mCOrg = New clsOrg
   If DefaultUserOrg Then
      Call SetDefaultUserOrg(mskOrgCode, txtOrgName, mCOrg)
   End If
   
   'UI
   mskReturnDate.text = gConstMskDate
   txtGFMISNo.text = ""
   optPV.value = True
   optF128.value = False
   lblDocType.Caption = "เลขที่ใบสำคัญจ่าย"
   txtRefDocNo.text = ""
   txtDocAmt.text = ""
   txtReqNo.text = ""
   txtReqPayAmt.text = ""
   txtRemainAmt.text = ""
   If cboName.ListCount > 0 Then
      cboName.listindex = 0
   Else
      cboName.listindex = -1
   End If
   txtRecPos.text = ""
   lblStage.Caption = ""
   
   'Valiable member
    mReturnComID = ""
    mRefDocID = ""
    mRefDocNo = ""
    mRefDocDate = ""
    mDocReqType = ""
    mE11_128_1_ID = ""
    mDataOpt = gREF_DOC_TYPE_PV
    mCurrentBudgetYear = cboBudgetYear.text
    mDebitDate = ""
    mGFMISNo = ""
    mDocAmt = ""
    mReqID = ""
    mReqNo = ""
    mReqPayAmt = ""
    mRemainAmt = ""
    mRecName = ""
    mRecPos = ""
    mPayEE = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearHeader", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional ByVal ref_type As String = gREF_DOC_TYPE_PV)
On Error GoTo ErrHandle
   
   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If
   
   Call ClearAllFieldWithOutBudgetYear(ref_type)
   
   txtCreateUser.text = ""
   txtCreateDate.text = ""
   txtUpdateUser.text = ""
   txtUpdateDate.text = ""
   lblStage.Caption = ""
   mStage = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailField()
On Error GoTo ErrHandle

   txtAccCode.text = ""
   txtAccCode.tag = ""
   txtAccName.text = ""
   
   txtExpBudgetType.text = ""
   txtExpenseName.text = ""
   
   txtReturnAmt.text = ""
   txtDebitAmt.text = ""
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailField")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailField", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle
        
   Select Case ScrMode
      Case Initial
         cboBudgetYear.Enabled = False
         
         mskOrgCode.Enabled = False
         txtOrgName.Enabled = False
         cmdFindOrg.Enabled = False
         
         mskReturnDate.Enabled = False
         txtGFMISNo.Enabled = False
         txtGFMISNo.Locked = True
         optPV.Enabled = False
         optF128.Enabled = False
         
         cboName.Enabled = False
         txtRecPos.Enabled = False
         txtRecPos.Locked = True

         grdData.Enabled = False
         
         cmdFindRefDocNo.Enabled = False
         cmdCalen.Enabled = False
         
         cmdSendCenter.Visible = False
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case Ready
         cboBudgetYear.Enabled = False
         
         mskOrgCode.Enabled = False
         cmdFindOrg.Enabled = False
         
         mskReturnDate.Enabled = False
         txtGFMISNo.Enabled = False
         txtGFMISNo.Locked = True
         optPV.Enabled = False
         optF128.Enabled = False
         
         cboName.Enabled = False
         txtRecPos.Enabled = False
         txtRecPos.Locked = True

         grdData.Enabled = True

         cmdFindRefDocNo.Enabled = False
         cmdCalen.Enabled = False
         
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
         
         If mStage <> "" Then
            If mStage <> "D" Then
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               cmdSendCenter.Caption = "ยกเลิกส่งส่วนกลาง"
               If mStage = "S" Then
                  cmdSendCenter.Visible = True
               Else
                  cmdSendCenter.Visible = False
               End If
            Else
               cmdEdit.Enabled = True
               cmdDelete.Enabled = True
               cmdSendCenter.Caption = "ส่งส่วนกลาง"
               cmdSendCenter.Visible = True
            End If
         End If
         
      Case Add
        
         cboBudgetYear.Enabled = True
         
         mskOrgCode.Enabled = False
         cmdFindOrg.Enabled = False
         
         mskReturnDate.Enabled = True
         txtGFMISNo.Enabled = True
         txtGFMISNo.Locked = False
         optPV.Enabled = True
         optF128.Enabled = True
         
         cboName.Enabled = True
         txtRecPos.Enabled = True
         txtRecPos.Locked = False
         grdData.Enabled = False

         cmdFindRefDocNo.Enabled = True
         cmdCalen.Enabled = True
         
         cmdSendCenter.Visible = False
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case edit
         cboBudgetYear.Enabled = False
         
         mskOrgCode.Enabled = False
         cmdFindOrg.Enabled = False
         
         mskReturnDate.Enabled = True
         cmdCalen.Enabled = True
         txtGFMISNo.Enabled = True
         txtGFMISNo.Locked = False
         optPV.Enabled = False
         optF128.Enabled = False
         
         cboName.Enabled = True
         txtRecPos.Enabled = True
         txtRecPos.Locked = False
         
         grdData.Enabled = False

         cmdFindRefDocNo.Enabled = False
         
         cmdSendCenter.Visible = False
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
                 
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ByVal Detail_Mode As Enum_ScrMode)
On Error GoTo ErrHandle
'Dim CaseDocType As String

   txtAccCode.Enabled = False
   txtAccName.Enabled = False
   
   Select Case (Detail_Mode)
      Case Initial:
         cmdSaveDetail.Visible = False
         cmdSaveDetail.Enabled = False
         txtReturnAmt.Enabled = False

      Case Ready:
    
         cmdSaveDetail.Enabled = True
         cmdSaveDetail.Visible = True
         
         grdData.Enabled = True
         txtReturnAmt.Enabled = True
         
      Case Add:
         txtRefDocNo.Enabled = False
         txtReturnAmt.Enabled = True
         cmdSaveDetail.Visible = True
         cmdSaveDetail.Enabled = True
         grdData.Enabled = False
         
      Case edit:
         txtRefDocNo.Enabled = False
         txtReturnAmt.Enabled = True
         txtReturnAmt.Enabled = True
         cmdSaveDetail.Visible = True
         cmdSaveDetail.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFindOrg, TabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
      
   Call SetCtrlProperty(mskReturnDate, TabIndex)
   Call SetSmartTextBoxProperty(txtGFMISNo, TabIndex, , eNumberOnly, 10, Align_Center)
   Call SetCtrlProperty(cmdCalen, TabIndex)
   Call SetCtrlProperty(optPV, TabIndex)
   Call SetCtrlProperty(optF128, TabIndex)

   Call SetSmartTextBoxProperty(txtRefDocNo, TabIndex, True)
   Call SetCtrlProperty(cmdFindRefDocNo, TabIndex, False)
   
   Call SetSmartTextBoxProperty(txtDocAmt, TabIndex, True, eCurrency)
   
   Call SetCtrlProperty(cboName, TabIndex, False)
   Call SetSmartTextBoxProperty(txtRecPos, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetSmartTextBoxProperty(txtAccCode, TabIndex, , , gMaxLengthAccCode)
   Call SetSmartTextBoxProperty(txtAccName, TabIndex, True)

   Call SetSmartTextBoxProperty(txtExpenseName, TabIndex, True)
   Call SetSmartTextBoxProperty(txtExpBudgetType, TabIndex, True)
   
   Call SetSmartTextBoxProperty(txtDebitAmt, TabIndex, True, eCurrency)
   Call SetSmartTextBoxProperty(txtReturnAmt, TabIndex, , eCurrency)
   
   Call SetCtrlProperty(cmdSaveDetail, TabIndex)
   
   Call SetCtrlProperty(cmdAdd, TabIndex)
   Call SetCtrlProperty(cmdEdit, TabIndex)
   Call SetCtrlProperty(cmdDelete, TabIndex)
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdSave, TabIndex)
   Call SetCtrlProperty(cmdCancel, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
   
   cboName.Clone = gCboOfficer
   cboName.LockLevel = cbsOffice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub cboName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call cboNameClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call cboNameClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboNameClick()
On Error GoTo ErrHandle

   If cboName.text = "" Then
      txtRecPos.text = ""
   Else
      txtRecPos.text = cboName.Text2
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboNameClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                 MAIN TRANSACTION BUTTON ZONE                   #
'#                                                                #
'##################################################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   MasterMode = Add
   DetailMode = Initial
   
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
   
   Call ClearHeader
   Call ClearField
   Call ClearDetailField
   
   If (cboBudgetYear.ListCount > 0) Then cboBudgetYear.listindex = 0
   mLock.UnlockUI
   With mskReturnDate
     If .Visible And .Enabled Then .SetFocus
   End With
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MasterMode = edit Then
      If Not GetData Then GoTo BEFORE_EXIT
      MasterMode = Ready
      DetailMode = Initial
         
      Call ClearDetailField
      Call SetDefaultToArray
         
      mCGridEX.Rebind
   
      Call FillHeaderData
      Call CalculateTotalAmt
      Call FillDetailData
   ElseIf MasterMode = Add Then
      MasterMode = Initial
      DetailMode = Initial
      Call ClearHeader
      Call ClearField
      Call ClearDetailField
   End If
   
   Call SetDetailMode(DetailMode)
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "โอนเงินเหลือจ่ายกลับส่วนกลาง"), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT
   
   If Not DeleteToDB Then GoTo BEFORE_EXIT
   
   Call ClearHeader
   Call ClearField
   Call ClearDetailField
   
   
   MasterMode = Initial
   DetailMode = Initial
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm2 = New frmJournalTracking
  If Not frm2.SelectCancel Then
      
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A110"
         frm2.P_DOC_ID = mReturnComID
         frm2.P_SERVICE_OPTION = "T"
         frm2.P_APP_CODE = "A1"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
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

   MasterMode = edit
   DetailMode = Ready
   
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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
Dim frm As frmACCS190s
Set frm = New frmACCS190s

   If gUser.ORG_CENTER <> "Y" Then
      frm.P_LOCK_ORG = True
   End If

   frm.Show vbModal

   If frm.P_SELECTED Then
      mReturnComID = frm.P_RETURN_COM_ID
      If Not GetData Then GoTo BEFORE_EXIT
      MasterMode = Ready
      DetailMode = Initial
         
     Call ClearDetailField
     Call SetDefaultToArray
         
     mCGridEX.Rebind
   
     Call FillHeaderData
     Call CalculateTotalAmt
     Call FillDetailData
     Call SetDetailMode(DetailMode)
     Call SetMode(Me, MasterMode)
     Call SetLocalMode(MasterMode)
   End If
   
   Unload frm
   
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

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sBudgetYear As String
Dim sOrgID As String
Dim sDebitDate As String
Dim sGFMISNo As String
Dim sRefType As String
Dim sDocReqType As String
Dim sDocId As String
Dim sDocNo As String
Dim sReqID As String
Dim sE11_128_1_ID As String
Dim sRecName As String
Dim sRecPos As String
Dim sTotalPayAmt As String

Dim i As Long
Dim sDetailCount As Long

InsertData = False

   sBudgetYear = cboBudgetYear.text
   sOrgID = mCOrg.ORG_ID
   sDebitDate = DateDMY2YMD(mskReturnDate.text)
   sGFMISNo = txtGFMISNo.text
   sRefType = mDataOpt
   sDocReqType = mDocReqType
   sDocId = mRefDocID
   sDocNo = txtRefDocNo.text
   sReqID = mReqID
   sE11_128_1_ID = mE11_128_1_ID
   sRecName = cboName.text
   sRecPos = txtRecPos.text
   sTotalPayAmt = UnFormat_Number(txtTotalReturnAmt.text)
   sDetailCount = grdData.ItemCount
       
   sServiceName = "A1_InsReturnCompound"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RETURN_DATE", sDebitDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_NO", sGFMISNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REF_TYPE", sRefType) Then GoTo BEFORE_EXIT
   Select Case sDocReqType
      Case "A" 'รหัสอ้างอิงใบสำคัญจ่าย
         If Not SASDAddVar(gSaSc, lngSin, "PV_ID", sDocId) Then GoTo BEFORE_EXIT
      Case "B" 'รหัสอ้างอิงใบสั่งซื้อ/ใบสั่งจ้าง
         If Not SASDAddVar(gSaSc, lngSin, "F128_ID", sDocId) Then GoTo BEFORE_EXIT
      Case "C" 'รหัสอ้างอิงใบสั่งซื้อ/ใบสั่งจ้างจากระบบจัดซื้อจัดจ้าง
         If Not SASDAddVar(gSaSc, lngSin, "E6_F128_ID", sDocId) Then GoTo BEFORE_EXIT
      Case "D" 'รหัสอ้างอิงใบสั่งซื้อ/ใบสั่งจ้างจากระบบจัดซื้อจัดจ้างวัสดุสำนักงาน
         If Not SASDAddVar(gSaSc, lngSin, "E10_F128_ID", sDocId) Then GoTo BEFORE_EXIT
      Case "E" 'รหัสอ้างอิงใบสั่งซื้อ/ใบสั่งจ้าง จากระบบจัดซื้อ E11
         If Not SASDAddVar(gSaSc, lngSin, "E11_F128_ID", sDocId) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "E11_F128_1_ID", sDocId) Then GoTo BEFORE_EXIT
      Case "F" 'รหัสอ้างอิงใบสัญญาซื้อขายจากระบบจัดซื้อ E11
         If Not SASDAddVar(gSaSc, lngSin, "E11_F109_ID", sDocId) Then GoTo BEFORE_EXIT
   End Select
   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", sReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECORDER_NAME", sRecName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECORDER_POS", sRecPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_RETURN_AMT", sTotalPayAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "DETAIL_RECORD_COUNT", sDetailCount) Then GoTo BEFORE_EXIT
   For i = 1 To sDetailCount
      If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_ID", mCArray(i, COL.C_EXP_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_D_ID", mCArray(i, COL.C_EXP_D_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "ACC_ID", mCArray(i, COL.C_ACC_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "RETURN_AMT", UnFormat_Number(mCArray(i, COL.C_RETURN_AMT)), i - 1) Then GoTo BEFORE_EXIT
   Next i

   If Not mCAccJournal.AddVar_InsAcc(lngSin) Then GoTo BEFORE_EXIT
  
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mReturnComID = SASDGetValue(gSaSc, lngSout, "RETURN_COM_ID")

   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData(ByVal service_option As String) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sReturnComID As String
Dim sBudgetYear As String
Dim sOrgID As String
Dim sDebitDate As String
Dim sGFMISNo As String
Dim sRefType As String
Dim sDocNo As String
Dim sRecName As String
Dim sRecPos As String
Dim sTotalPayAmt As String

Dim i As Long
Dim sDetailCount As Long

UpdateData = False

   sReturnComID = mReturnComID
   sOrgID = mCOrg.ORG_ID
   sBudgetYear = cboBudgetYear.text
   sDebitDate = DateDMY2YMD(mskReturnDate.text)
   sGFMISNo = txtGFMISNo.text
   sRefType = mDataOpt
   sRecName = cboName.text
   sRecPos = txtRecPos.text
   sDocNo = txtRefDocNo.text
   sTotalPayAmt = UnFormat_Number(txtTotalReturnAmt.text)
   sDetailCount = grdData.ItemCount
      
   sServiceName = "A1_UpdReturnCompound"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", service_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RETURN_COM_ID", sReturnComID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RETURN_DATE", sDebitDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "GFMIS_NO", sGFMISNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REF_TYPE", sRefType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECORDER_NAME", sRecName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECORDER_POS", sRecPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_RETURN_AMT", sTotalPayAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", sDetailCount) Then GoTo BEFORE_EXIT
   For i = 1 To sDetailCount
      If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_ID", mCArray(i, COL.C_EXP_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_D_ID", mCArray(i, COL.C_EXP_D_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "ACC_ID", mCArray(i, COL.C_ACC_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "RETURN_AMT", UnFormat_Number(mCArray(i, COL.C_RETURN_AMT)), i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   If service_option = "U" Then
      If Not mCAccJournal.AddVar_InsAcc(lngSin) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Function LookUpAccJournal(ByRef sJournalDesc As String, Optional bDelete As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sOrgID As String
Dim sBudgetYear As String
Dim sTotalAmt As String
Dim sTransferDate As String
Dim sEfType As String

   LookUpAccJournal = False
   
   Set mCAccJournal = New clsAccJournal

   sBudgetYear = cboBudgetYear.text
   sOrgID = mCOrg.ORG_ID
   sTotalAmt = Unformat_Money(txtTotalReturnAmt.text)
   sTransferDate = DateDMY2YMD(mskReturnDate.text)
   sJournalDesc = "โอนเงินเหลือจ่ายกลับส่วนกลาง (กรณีเงินเหลือจากการเบิกจ่ายข้ามปี) อ้างอิงเอกสาร "
   If optPV.value = True Then
    sJournalDesc = sJournalDesc & " ใบสำคัญจ่ายเลขที่ "
   Else
    sJournalDesc = sJournalDesc & " พ.1-28 เลขที่"
   End If
   sJournalDesc = sJournalDesc & txtRefDocNo.text & " (เลขที่ฎีกา " & txtReqNo.text & ") จำนวนเงิน " & txtTotalReturnAmt.text
   sEfType = "EF18"
   
   Call mCAccJournal.Initialize
   Call mCAccJournal.AddHeader(sBudgetYear, sOrgID, sTransferDate, sJournalDesc, sEfType, mJournalId)
   
   Call mCAccJournal.AddJrDetail("D", sTotalAmt, "", "M160", "", "")
   Call mCAccJournal.AddJrDetail("C", sTotalAmt, "", "M295", "", "")
   
   If Not bDelete Then
      If Not mCAccJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   End If

   LookUpAccJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sJournalDesc As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LookUpAccJournal(sJournalDesc) Then GoTo BEFORE_EXIT
   
   Select Case MasterMode
      Case Add
         If Not InsertData Then GoTo BEFORE_EXIT
      Case edit
         If Not UpdateData("U") Then GoTo BEFORE_EXIT
   End Select
   
   If Not GetData Then GoTo BEFORE_EXIT
   MasterMode = Ready
   DetailMode = Initial
         
   Call ClearDetailField
   Call SetDefaultToArray
         
   mCGridEX.Rebind
   
   Call FillHeaderData
   Call CalculateTotalAmt
   Call FillDetailData
   Call SetDetailMode(DetailMode)
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)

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

Private Function AskChageBudgetYear() As Boolean
On Error GoTo ErrHandle

   If Not MsgBox("ข้อมูลรายการ " & TITLE_NAME & " จะถูกล้าง" & _
                  vbNewLine & _
                  "ต้องการแก้ไขปีงบประมาณหรือไม่", _
                  vbYesNo + vbQuestion + vbDefaultButton2, _
                  MSG_TITLE_QUESTION) = vbNo Then
      AskChageBudgetYear = False
   Else
      AskChageBudgetYear = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AskChageBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "AskChageBudgetYear", gErrhandler.LastErrMsg
End Function

Private Sub ClearAllFieldWithOutBudgetYear(Optional ByVal ref_type As String = gREF_DOC_TYPE_PV)
On Error GoTo ErrHandle
   
   Set mCOrg = New clsOrg
   Call SetDefaultUserOrg(mskOrgCode, txtOrgName, mCOrg)
   
   Call ClearAllFieldWithOutBudgetYearAndOrg(ref_type)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllFieldWithOutBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "ClearAllFieldWithOutBudgetYear", gErrhandler.LastErrMsg
End Sub

Private Sub ClearAllFieldWithOutBudgetYearAndOrg(Optional ByVal ref_type As String = gREF_DOC_TYPE_PV)
On Error GoTo ErrHandle
   'UI
   mskReturnDate.text = gConstMskDate
   txtGFMISNo.text = ""
   If ref_type = gREF_DOC_TYPE_PV Then
      optPV.value = True
      optF128.value = False
      mDataOpt = gREF_DOC_TYPE_PV
   Else
      optPV.value = False
      optF128.value = True
      mDataOpt = gREF_DOC_TYPE_F128
   End If
   txtRefDocNo.text = ""
   txtDocAmt.text = ""
   txtReqNo.text = ""
   txtReqPayAmt.text = ""
   txtRemainAmt.text = ""
   cboName.text = ""
   cboName.listindex = -1
   txtRecPos.text = ""
   lblStage.Caption = ""
   'Valiable member
    mReturnComID = ""
    mRefDocID = ""
    mRefDocNo = ""
    mRefDocDate = ""
    mDocReqType = ""
    mE11_128_1_ID = ""
'    mDataOpt = ref_type
    mCurrentBudgetYear = cboBudgetYear.text
    mDebitDate = ""
    mGFMISNo = ""
    mDocAmt = ""
    mReqID = ""
    mReqNo = ""
    mReqPayAmt = ""
    mRemainAmt = ""
    mRecName = ""
    mRecPos = ""
    mPayEE = ""
    
    txtTotalDebitAmt.text = ""
    txtTotalReturnAmt.text = ""
    txtAccCode.text = ""
    txtAccName.text = ""
    txtExpenseName.text = ""
    txtExpBudgetType.text = ""
    txtDebitAmt.text = ""
    txtReturnAmt.text = ""
   
   mCArrayDefault.Clear
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllFieldWithOutBudgetYearAndOrg")
   Err.Raise gErrhandler.LastErrNo, "ClearAllFieldWithOutBudgetYearAndOrg", gErrhandler.LastErrMsg
End Sub

Private Sub OnCboBudetYearClick()
On Error GoTo ErrHandle

   If cboBudgetYear.text = mCurrentBudgetYear Then
      GoTo BEFORE_EXIT
   End If
   
   mCurrentBudgetYear = cboBudgetYear.text
   
   If AskChageBudgetYear Then
      If mCurrentBudgetYear <> "" Then
          cboBudgetYear.text = mCurrentBudgetYear
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call ClearAllFieldWithOutBudgetYear(gREF_DOC_TYPE_PV)
   
   Call CalculateTotalAmt
   
   DetailMode = Initial
   Call ClearDetailField
   Call SetDetailMode(DetailMode)
   
   mCurrentBudgetYear = cboBudgetYear.text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCboBudetYearClick")
   Err.Raise gErrhandler.LastErrNo, "OnCboBudetYearClick", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCboBudetYearClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCboBudetYearClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                      DETAIL BUTTON ZONE                        #
'#                                                                #
'##################################################################

Private Function ValidateData_Detail() As Boolean
On Error GoTo ErrHandle
Dim dblPayAmt As Double
Dim dblDebitAmt As Double

   ValidateData_Detail = False

   If Trim$(txtReturnAmt.text) <> "" Then
      dblPayAmt = CDbl(Unformat_Money(txtReturnAmt.text))
      dblDebitAmt = CDbl(Unformat_Money(txtDebitAmt.text))
      
      If dblPayAmt > dblDebitAmt Then
            MsgBox lblPayAmt.Caption & "ต้องไม่มากกว่า " & lblDebitAmt.Caption & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtReturnAmt.Visible And txtReturnAmt.Enabled Then
               txtReturnAmt.SetFocus
            End If
            GoTo BEFORE_EXIT
      End If
   End If

   ValidateData_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Detail", gErrhandler.LastErrMsg
End Function

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
Dim tmpIndex As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   tmpIndex = grdData.row
   
   If Not ValidateData_Detail Then GoTo BEFORE_EXIT
   
   Call FillDetail
   mCGridEX.Rebind
   Call CalculateTotalAmt
   
   grdData.row = tmpIndex
      
   mLock.UnlockUI
   With txtReturnAmt
     If .Visible And .Enabled Then .SetFocus
   End With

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

Private Sub SetDefaultToArray()
On Error GoTo ErrHandle
Dim pData() As String
Dim i As Long
Dim Rowcount As Long

   mCArray.Clear
   mCGridEX.Rebind

   Rowcount = mCArrayDefault.ItemCount

   ReDim pData(COL.C_COUNT) As String
   For i = 1 To Rowcount
      pData(COL.C_EXP_ID) = mCArrayDefault(i, COL.C_EXP_ID)
      pData(COL.C_EXP_D_ID) = mCArrayDefault(i, COL.C_EXP_D_ID)
      pData(COL.C_ACC_ID) = mCArrayDefault(i, COL.C_ACC_ID)
      pData(COL.C_ACC_CODE) = mCArrayDefault(i, COL.C_ACC_CODE)
      pData(COL.C_ACC_NAME) = mCArrayDefault(i, COL.C_ACC_NAME)
      pData(COL.C_BUDGET_TYPE) = mCArrayDefault(i, COL.C_BUDGET_TYPE)
      pData(COL.C_EXP_NAME) = mCArrayDefault(i, COL.C_EXP_NAME)
      pData(COL.C_DEBIT_AMT) = mCArrayDefault(i, COL.C_DEBIT_AMT)
      pData(COL.C_RETURN_AMT) = mCArrayDefault(i, COL.C_RETURN_AMT)
      
      mCArray.Add pData
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultToArray")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillDetailData()
On Error GoTo ErrHandle
   
   Dim sAccId As String
   Dim sExpId As String
   Dim sRetMoney As String
   Dim sRemReserveAmt As String
   Dim sDiffAmt As String

   If mCArray(grdData.row, COL.C_ACC_ID) = "" Then GoTo BEFORE_EXIT

   txtAccCode.text = mCArray(grdData.row, COL.C_ACC_CODE)
   txtAccName.text = mCArray(grdData.row, COL.C_ACC_NAME)
   txtExpenseName.text = mCArray(grdData.row, COL.C_EXP_NAME)
   txtExpBudgetType.text = mCArray(grdData.row, COL.C_BUDGET_TYPE)
   txtDebitAmt.text = mCArray(grdData.row, COL.C_DEBIT_AMT)
   txtReturnAmt.text = mCArray(grdData.row, COL.C_RETURN_AMT)
   sAccId = mCArray(grdData.row, COL.C_ACC_ID)
   txtAccCode.tag = sAccId

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetailData")
   Err.Raise gErrhandler.LastErrNo, "FillDetailData", gErrhandler.LastErrMsg
End Sub

Private Sub FillHeaderData()
On Error GoTo ErrHandle
   
   If mCurrentBudgetYear <> "" Then
      cboBudgetYear.text = mCurrentBudgetYear
   End If
   If mCOrg.ORG_FULLCODE <> "" Then
      mskOrgCode.text = mCOrg.ORG_FULLCODE
      Call GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG)
   End If
   If mDebitDate <> "" Then
      mskReturnDate.text = ThaiDate(mDebitDate)
   End If
   If mGFMISNo <> "" Then
      txtGFMISNo.text = mGFMISNo
   End If
   If mDataOpt <> "" Then
      If mDataOpt = gREF_DOC_TYPE_PV Then
         optPV.value = True
         optF128.value = False
         lblDocType.Caption = "เลขที่ใบสำคัญจ่าย"
      Else
         optPV.value = False
         optF128.value = True
         lblDocType.Caption = "เลขที่ พ.1-28"
      End If
   End If
   txtRefDocNo.text = mRefDocNo
   If mDocAmt = "" Then mDocAmt = "0.00"
   txtDocAmt.text = Format_Number(mDocAmt)
   txtReqNo.text = mReqNo
   If mReqPayAmt = "" Then mReqPayAmt = "0.00"
   txtReqPayAmt.text = Format_Number(mReqPayAmt)
   If mRemainAmt = "" Then mRemainAmt = "0.00"
   txtRemainAmt.text = Format_Number(mRemainAmt)
   If mRecName <> "" Then
      cboName.text = mRecName
   End If
   If mRecPos <> "" Then
      txtRecPos.text = mRecPos
   End If
   If mStage <> "" Then
      If mStage = "R" Then
         lblStage.Caption = "สถานะ : ส่วนกลางบันทึกรับโอนแล้ว"
      ElseIf mStage = "S" Then
         lblStage.Caption = "สถานะ : ส่งส่วนกลาง"
      Else
         lblStage.Caption = "สถานะ : ร่าง"
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillHeaderData")
   Err.Raise gErrhandler.LastErrNo, "FillHeaderData", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail()
On Error GoTo ErrHandle
Dim TempGrdRow As Integer

   TempGrdRow = grdData.row
   
   mCArray(grdData.row, COL.C_RETURN_AMT) = Format_Number(txtReturnAmt.text)
   
   mCGridEX.Rebind
   
   Call CalculateTotalAmt
   
   grdData.row = TempGrdRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSendCenter_Click()
On Error GoTo ErrHandle
Dim sJournalDesc As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mStage = "" Then GoTo BEFORE_EXIT
   If Not ValidateData Then GoTo BEFORE_EXIT
  
   If mStage = "D" Then
      If Not UpdateData("S") Then GoTo BEFORE_EXIT
   ElseIf mStage = "S" Then
      If Not UpdateData("C") Then GoTo BEFORE_EXIT
   End If
   If Not GetData Then GoTo BEFORE_EXIT
   MasterMode = Ready
   DetailMode = Initial
         
   Call ClearDetailField
   Call SetDefaultToArray
         
   mCGridEX.Rebind
   
   Call FillHeaderData
   Call CalculateTotalAmt
   Call FillDetailData
   Call SetDetailMode(DetailMode)
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)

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

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillDetailData
   
   mLock.UnlockUI
   With txtReturnAmt
     If .Visible And .Enabled Then .SetFocus
   End With
   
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

Private Sub mskReturnDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskReturnDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskReturnDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtRefDocNo.text = "" Then GoTo BEFORE_EXIT

   Call ClearAllFieldWithOutBudgetYearAndOrg(mDataOpt)
   
   mCArrayDefault.Clear
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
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
   
   Call ClickCalendar(mskReturnDate)
   
   mLock.UnlockUI
   With mskReturnDate
     If .Visible And .Enabled Then .SetFocus
   End With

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

Private Sub cmdFindOrg_Click()
On Error GoTo ErrHandle

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg, ALL_ORG) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCOrg = New clsOrg

   txtOrgName.text = ""
   
   Call ClearAllFieldWithOutBudgetYearAndOrg(gREF_DOC_TYPE_PV)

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

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then
      mskOrgCode.text = gConstOrgAddressFormat
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName.text = mCOrg.Org_Name

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindRefDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If optPV.value Then
      Dim frm190_1 As frmACCS190_1
      Set frm190_1 = New frmACCS190_1
      
      mDataOpt = gREF_DOC_TYPE_PV
      
      frm190_1.P_LOCK_ORG = True
      frm190_1.P_ORG_CODE = mskOrgCode.text
      frm190_1.P_BUDGET_YEAR = cboBudgetYear.text
      frm190_1.P_DATA_OPTION = mDataOpt
      frm190_1.Show vbModal
      
      If frm190_1.P_SELECTED Then
         mRefDocID = frm190_1.P_DOC_ID
         mDocReqType = frm190_1.P_DOC_REQ_TYPE
         mE11_128_1_ID = frm190_1.P_E11_F128_1_ID
         If Not GetDataByDoc() Then GoTo BEFORE_EXIT
         
         'MasterMode = Ready
         DetailMode = Ready
         
         Call ClearDetailField
         Call SetDefaultToArray
         
         mCGridEX.Rebind
         
         Call CalculateTotalAmt
         Call FillDetailData
         Call SetDetailMode(DetailMode)
      End If

      Unload frm190_1
      
      If Not frm190_1 Is Nothing Then Set frm190_1 = Nothing
   Else
      Dim frm190_2 As frmACCS190_2
      Set frm190_2 = New frmACCS190_2
      
      mDataOpt = gREF_DOC_TYPE_F128
      
      frm190_2.P_LOCK_ORG = True
      frm190_2.P_ORG_CODE = mskOrgCode.text
      frm190_2.P_BUDGET_YEAR = cboBudgetYear.text
      frm190_2.P_DATA_OPTION = mDataOpt
      frm190_2.Show vbModal
      
      If frm190_2.P_SELECTED Then
         mRefDocID = frm190_2.P_DOC_ID
         mDocReqType = frm190_2.P_DOC_REQ_TYPE
         mE11_128_1_ID = frm190_2.P_E11_F128_1_ID
         If Not GetDataByDoc() Then GoTo BEFORE_EXIT
         
         'MasterMode = Ready
         DetailMode = Ready
         
         Call ClearDetailField
         Call SetDefaultToArray
         
         mCGridEX.Rebind
         
         Call CalculateTotalAmt
         Call FillDetailData
         Call SetDetailMode(DetailMode)
      End If

      Unload frm190_2
      
      If Not frm190_2 Is Nothing Then Set frm190_2 = Nothing
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindRefDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPV_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mDataOpt = gREF_DOC_TYPE_PV Then GoTo BEFORE_EXIT
   
   If MsgBox("ต้องการเปลี่ยนประเภทเอกสาร ใช่หรือไม่", _
               vbYesNo + vbQuestion + vbDefaultButton2, _
               MSG_TITLE_QUESTION) = vbNo Then
      If optPV.value = True Then
         optF128.value = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   mDataOpt = gREF_DOC_TYPE_PV
      
   'Call ClearField(mDataOpt)
   'Call ClearDetailField
   Call ClearAllFieldWithOutBudgetYear(mDataOpt)
   Call SetControlUI(mDataOpt)
   
   DetailMode = Initial
   Call SetDetailMode(DetailMode)
   
   mCArrayDefault.Clear
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optPV_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetControlUI(DocType As String)
On Error GoTo ErrHandle
   
   Call initGrid
   
   Select Case (DocType)
      Case gREF_DOC_TYPE_PV
         optPV.value = True
         optF128.value = False
         lblDocType.Caption = "เลขที่ใบสำคัญจ่าย"
      Case gREF_DOC_TYPE_F128
         optPV.value = False
         optF128.value = True
         lblDocType.Caption = "เลขที่ พ.1-28"
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMainUI")
   Err.Raise gErrhandler.LastErrNo, "SetMainUI", gErrhandler.LastErrMsg
End Sub

Private Sub optF128_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mDataOpt = gREF_DOC_TYPE_F128 Then GoTo BEFORE_EXIT
       
   If MsgBox("ต้องการเปลี่ยนประเภทเอกสาร ใช่หรือไม่", _
               vbYesNo + vbQuestion + vbDefaultButton2, _
               MSG_TITLE_QUESTION) = vbNo _
               Then
      optPV.value = True
      GoTo BEFORE_EXIT
   End If

   mDataOpt = gREF_DOC_TYPE_F128
   
   'Call ClearField(mDataOpt)
   'Call ClearDetailField
   Call ClearAllFieldWithOutBudgetYear(mDataOpt)
   Call SetControlUI(mDataOpt)
   
   DetailMode = Initial
   Call SetDetailMode(DetailMode)
   
   mCArrayDefault.Clear
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optF128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                       FORM EVENT ZONE                          #
'#                                                                #
'##################################################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call Me.Refresh

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MakeButtonInvisibled()
On Error GoTo ErrHandle

   cmdAdd.Visible = False
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdSearch.Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MakeButtonInvisibled")
   Err.Raise gErrhandler.LastErrNo, "MakeButtonInvisibled", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lngOrgType As Long
   Dim blnRetLoadBudgetYear As Boolean

   Set mCGridEX = New CGridEX
   Set mCArrayDefault = New CgrdArray
   Set mCArray = New CgrdArray
   Set mCOrg = New clsOrg

   Me.tag = SCREEN_ID

   '########### PERMISSION SETTING ZONE ###########
   
   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   lblStage.Caption = ""
   
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   
   MasterMode = Initial
   DetailMode = Initial
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
         
   lngOrgType = IIf(gUser.ORG_CENTER = "Y", B_CENTER_BUDGET, B_BRANCH_BUDGET)
   blnRetLoadBudgetYear = LoadDataCBO_BudgetYear(cboBudgetYear, lngOrgType, gUser.ORG_ID)
   
   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
      mCurrentBudgetYear = cboBudgetYear.text
   End If
   
   If Not blnRetLoadBudgetYear Or mDataOpt = "" Then
      mDataOpt = gREF_DOC_TYPE_PV
      optPV.value = True
      Call SetControlUI(mDataOpt)
      Call SetDefaultUserOrg(mskOrgCode, txtOrgName, mCOrg)
      
      GoTo BEFORE_EXIT
   End If
   
   Call SetDefaultUserOrg(mskOrgCode, txtOrgName, mCOrg)
   
   txtGFMISNo.text = ""
   txtRecPos.text = ""
   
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
   Set mCGridEX = Nothing
   Set mCArrayDefault = Nothing
   Set mCArray = Nothing
   Set mCOrg = Nothing
   Set frmACCS190 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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


