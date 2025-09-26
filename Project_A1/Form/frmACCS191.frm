VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS191 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   7050
      TabIndex        =   87
      Top             =   6720
      Width           =   1905
   End
   Begin EMS.ComboSelect cboExpItem 
      Height          =   315
      Left            =   5520
      TabIndex        =   31
      Top             =   6750
      Visible         =   0   'False
      Width           =   1485
      _ExtentX        =   2619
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
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2740
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraDetail 
         BackColor       =   &H00E8EFE0&
         Height          =   4455
         Index           =   1
         Left            =   90
         TabIndex        =   54
         Top             =   1800
         Width           =   11505
         Begin VB.CheckBox chkSendCenter 
            BackColor       =   &H00E8EFE0&
            Caption         =   "นำส่งส่วนกลาง"
            Height          =   255
            Left            =   7920
            TabIndex        =   69
            Top             =   330
            Width           =   1575
         End
         Begin EMS.SmartTextBox txtAdjustAmt 
            Height          =   315
            Left            =   5370
            TabIndex        =   58
            Top             =   300
            Width           =   2325
            _ExtentX        =   4101
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.Frame Frame1 
            BackColor       =   &H00E8EFE0&
            Height          =   3195
            Left            =   150
            TabIndex        =   55
            Top             =   930
            Width           =   11205
            Begin VB.Frame fraCenterRec 
               BackColor       =   &H00E8EFE0&
               Caption         =   "รายละเอียดการบันทึกรับจากส่วนกลาง"
               Height          =   2775
               Left            =   4760
               TabIndex        =   76
               Top             =   240
               Width           =   6250
               Begin VB.CommandButton cmdDate 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   2
                  Left            =   3360
                  Style           =   1  'Graphical
                  TabIndex        =   86
                  Top             =   960
                  Width           =   375
               End
               Begin VB.CheckBox chkReceive 
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ได้รับเงินโอน"
                  Height          =   255
                  Left            =   2190
                  TabIndex        =   85
                  Top             =   570
                  Width           =   1455
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   315
                  Index           =   2
                  Left            =   2190
                  TabIndex        =   77
                  Top             =   960
                  Width           =   1140
                  _ExtentX        =   2011
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtCenterRecGF 
                  Height          =   315
                  Left            =   2190
                  TabIndex        =   79
                  Top             =   1320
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
               Begin EMS.ComboSelect cboCenterRecName 
                  Height          =   315
                  Left            =   2190
                  TabIndex        =   81
                  Top             =   1680
                  Width           =   3750
                  _ExtentX        =   6615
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
               Begin EMS.SmartTextBox txtCenterRecPos 
                  Height          =   315
                  Left            =   2190
                  TabIndex        =   82
                  Top             =   2040
                  Width           =   3750
                  _ExtentX        =   6615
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
               Begin VB.Label lblCenterRecPos 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ตำแหน่งผู้รับโอน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   900
                  TabIndex        =   84
                  Top             =   2100
                  Width           =   1185
               End
               Begin VB.Label lblCenterRecName 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ชื่อผู้รับโอน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   1305
                  TabIndex        =   83
                  Top             =   1740
                  Width           =   780
               End
               Begin VB.Label lblCenterRecGF 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เลขที่อ้างอิงตามระบบ GFMIS"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   80
                  Top             =   1380
                  Width           =   1965
               End
               Begin VB.Label lblDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่รับเงินโอน"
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
                  Index           =   2
                  Left            =   1020
                  TabIndex        =   78
                  Top             =   1020
                  Width           =   1065
               End
            End
            Begin VB.Frame fraSendCenter 
               BackColor       =   &H00E8EFE0&
               Caption         =   "รายละเอียดการนำส่ง"
               Height          =   2775
               Left            =   200
               TabIndex        =   70
               Top             =   240
               Width           =   4500
               Begin VB.CommandButton cmdDate 
                  Enabled         =   0   'False
                  Height          =   315
                  Index           =   1
                  Left            =   3360
                  Style           =   1  'Graphical
                  TabIndex        =   71
                  Top             =   570
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtSendGF 
                  Height          =   315
                  Left            =   2190
                  TabIndex        =   72
                  Top             =   960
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   315
                  Index           =   1
                  Left            =   2190
                  TabIndex        =   73
                  Top             =   570
                  Width           =   1140
                  _ExtentX        =   2011
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin VB.Label lblDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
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
                  Index           =   1
                  Left            =   780
                  TabIndex        =   75
                  Top             =   630
                  Width           =   1305
               End
               Begin VB.Label lblSendGF 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เลขที่อ้างอิงตามระบบ GFMIS"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   74
                  Top             =   1020
                  Width           =   1965
               End
            End
         End
         Begin EMS.SmartTextBox txtFundCode 
            Height          =   315
            Left            =   1545
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   300
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin VB.Label lblFundCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสศูนย์ต้นทุน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   57
            Top             =   360
            Width           =   1080
         End
         Begin VB.Label lblAdjustAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ปรับยอด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3795
            TabIndex        =   56
            Top             =   360
            Width           =   1470
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1605
         Left            =   90
         TabIndex        =   26
         Top             =   120
         Width           =   11535
         Begin VB.ComboBox cboInsType 
            Height          =   315
            Left            =   6915
            Style           =   2  'Dropdown List
            TabIndex        =   60
            Top             =   840
            Width           =   2355
         End
         Begin VB.OptionButton optRefDoc 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปรับยอดลดลง"
            Height          =   315
            Index           =   1
            Left            =   8730
            TabIndex        =   8
            Top             =   480
            Width           =   1455
         End
         Begin VB.OptionButton optRefDoc 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปรับยอดเพิ่มขึ้น"
            Height          =   315
            Index           =   0
            Left            =   6915
            TabIndex        =   7
            Top             =   480
            Width           =   1635
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            Left            =   2510
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   480
            Width           =   375
         End
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            Left            =   6915
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   1200
            Width           =   1395
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   2070
            TabIndex        =   3
            Top             =   120
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1320
            TabIndex        =   5
            Top             =   480
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2475
            TabIndex        =   4
            Top             =   135
            Width           =   3510
            _ExtentX        =   6191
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1320
            TabIndex        =   2
            Top             =   120
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtJ9No 
            Height          =   315
            Left            =   4350
            TabIndex        =   16
            Top             =   480
            Width           =   1635
            _ExtentX        =   2884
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
         Begin EMS.ComboSelect cboRecName 
            Height          =   315
            Left            =   1320
            TabIndex        =   62
            Top             =   840
            Width           =   3750
            _ExtentX        =   6615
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
         Begin EMS.SmartTextBox txtRecPos 
            Height          =   315
            Left            =   1320
            TabIndex        =   63
            Top             =   1200
            Width           =   3750
            _ExtentX        =   6615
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
         Begin EMS.SmartTextBox txtBookBankName 
            Height          =   315
            Left            =   6915
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   135
            Width           =   4570
            _ExtentX        =   8070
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
         Begin VB.Label lblRefDoc 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภท"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6060
            TabIndex        =   68
            Top             =   540
            Width           =   735
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblBookBankName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6255
            TabIndex        =   67
            Top             =   195
            Width           =   540
         End
         Begin VB.Label lblRecName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   450
            TabIndex        =   65
            Top             =   900
            Width           =   735
         End
         Begin VB.Label lblRecPos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   45
            TabIndex        =   64
            Top             =   1260
            Width           =   1140
         End
         Begin VB.Label lblInsType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เพิ่ม/ลดที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5700
            TabIndex        =   61
            Top             =   900
            Width           =   1095
         End
         Begin VB.Label lblJ9No 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เอกสาร J9"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3105
            TabIndex        =   30
            Top             =   540
            Width           =   1095
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   465
            TabIndex        =   29
            Top             =   180
            Width           =   720
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "การ์ดของปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5220
            TabIndex        =   28
            Top             =   1260
            Width           =   1575
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ลงรายการ"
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
            Index           =   0
            Left            =   165
            TabIndex        =   27
            Top             =   540
            Width           =   1020
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   495
         Left            =   120
         TabIndex        =   17
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   18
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
            TabIndex        =   19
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
            TabIndex        =   20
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
            Left            =   9540
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   90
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
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   25
            Top             =   60
            Width           =   735
         End
         Begin VB.Label lblUpdateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   24
            Top             =   60
            Width           =   915
         End
         Begin VB.Label lblCreateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   23
            Top             =   60
            Width           =   855
         End
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   22
            Top             =   60
            Width           =   555
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดรายการปรับยอด"
         Height          =   4455
         Index           =   0
         Left            =   90
         TabIndex        =   32
         Top             =   1800
         Width           =   11505
         Begin GridEX20.GridEX grdData 
            Height          =   1695
            Left            =   90
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   330
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   2990
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            ContScroll      =   -1  'True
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
            FormatStyle(1)  =   "frmACCS191.frx":0000
            FormatStyle(2)  =   "frmACCS191.frx":015C
            FormatStyle(3)  =   "frmACCS191.frx":020C
            FormatStyle(4)  =   "frmACCS191.frx":02C0
            FormatStyle(5)  =   "frmACCS191.frx":0398
            FormatStyle(6)  =   "frmACCS191.frx":0450
            FormatStyle(7)  =   "frmACCS191.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS191.frx":0550
         End
         Begin EMS.SmartTextBox txtTotalAmt 
            Height          =   315
            Left            =   9480
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   2070
            Width           =   1905
            _ExtentX        =   3360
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
         Begin VB.Frame Frame4 
            BackColor       =   &H00E8EFE0&
            Height          =   1755
            Left            =   90
            TabIndex        =   33
            Top             =   2400
            Width           =   11325
            Begin VB.CommandButton cmdAccount 
               Caption         =   "..."
               Height          =   315
               Left            =   2520
               TabIndex        =   35
               Top             =   240
               Width           =   345
            End
            Begin EMS.SmartTextBox txtBudgetType 
               Height          =   315
               Left            =   7140
               TabIndex        =   34
               TabStop         =   0   'False
               Top             =   600
               Width           =   2445
               _ExtentX        =   4313
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   9999999999999.99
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
            Begin EMS.SmartTextBox txtBalance 
               Height          =   315
               Left            =   1770
               TabIndex        =   38
               TabStop         =   0   'False
               Top             =   960
               Width           =   2415
               _ExtentX        =   4260
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   9999999999999.99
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
            Begin EMS.SmartTextBox txtAmount 
               Height          =   315
               Left            =   1770
               TabIndex        =   39
               Top             =   1320
               Width           =   2415
               _ExtentX        =   4260
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   16777215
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
            Begin EMS.SmartTextBox txtAccCode 
               Height          =   315
               Left            =   1770
               TabIndex        =   40
               Top             =   240
               Width           =   690
               _ExtentX        =   1217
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
            Begin EMS.SmartTextBox txtAccName 
               Height          =   315
               Left            =   2940
               TabIndex        =   41
               TabStop         =   0   'False
               Top             =   240
               Width           =   6645
               _ExtentX        =   11721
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
            Begin EMS.SmartTextBox txtExpName 
               Height          =   315
               Left            =   1770
               TabIndex        =   42
               TabStop         =   0   'False
               Top             =   600
               Width           =   3945
               _ExtentX        =   6959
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
            Begin VB.CommandButton cmdDelList 
               Caption         =   "ลบรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   36
               Top             =   990
               Width           =   1335
            End
            Begin VB.CommandButton cmdCancelList 
               Caption         =   "ยกเลิกรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   43
               Top             =   990
               Width           =   1335
            End
            Begin VB.CommandButton cmdEditList 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   45
               Top             =   615
               Width           =   1335
            End
            Begin VB.CommandButton cmdAddList 
               Caption         =   "เพิ่มรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   37
               Top             =   240
               Width           =   1335
            End
            Begin VB.CommandButton cmdSaveList 
               Caption         =   "บันทึกรายการ"
               Height          =   315
               Left            =   9810
               TabIndex        =   44
               Top             =   615
               Width           =   1335
            End
            Begin VB.Label lblBalance 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "งบประมาณคงเหลือ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   330
               TabIndex        =   50
               Top             =   1020
               Width           =   1305
            End
            Begin VB.Label lblAmount 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเงินที่ปรับยอด"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   165
               TabIndex        =   49
               Top             =   1380
               Width           =   1470
            End
            Begin VB.Label lblAccCode 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสบัญชี"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1005
               TabIndex        =   48
               Top             =   300
               Width           =   630
            End
            Begin VB.Label lblType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รายการค่าใช้จ่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   450
               TabIndex        =   47
               Top             =   660
               Width           =   1185
            End
            Begin VB.Label lblBudgetType 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทงบประมาณ"
               Height          =   195
               Left            =   5790
               TabIndex        =   46
               Top             =   660
               Width           =   1395
            End
         End
         Begin VB.Label lblTotal 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9090
            TabIndex        =   53
            Top             =   2070
            Width           =   285
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS191"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS191"
Private Const SCREEN_ID = "ACCS191"
Private Const TITLE_NAME = "ปรับปรุงยอดเงินฝากคลัง"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg

Private mAdjustId As String
Private mBookBankId As String
Private mBookBankName As String
Private mBudgetYear As String
Private mAccountId As String
Private mExpId As String
Private mExpDetailId As String
Private mOldOrgId As String
Private mExpSelectedRow As Long
Private mIndexCboBudgetYear As Long

Private mClsJournal As clsAccJournal
Private iMode As Enum_ScrMode
Private iDetailMode As Enum_ScrMode

Private Const CONST_COMBO_ADD_STORE = "เพิ่มในบัญชีคลัง"
Private Const CONST_COMBO_ADD_EXPENSE_CARD = "เพิ่มในการ์ดงบประมาณ"
Private Const CONST_COMBO_DEL_STORE = "ลดในบัญชีคลัง"
Private Const CONST_COMBO_DEL_EXPENSE_CARD = "ลดในการ์ดงบประมาณ"

Private Enum COL
      C_ACC_CODE = 0
      C_ACC_NAME
      C_EXP_NAME
      C_BUDGET_TYPE
      C_ADJUST_AMT
      C_BALANCE_AMT
      C_ACC_ID
      C_EXP_ID
      C_EXP_D_ID
      C_COUNT
End Enum

Private Enum COL_EXP
      C_EXP_NAME = 0
      C_AVI_MONEY
      C_EXP_ID
      C_EXP_D_ID
      C_BUDGET_TYPE
      C_COUNT
End Enum

Private Enum COL_ACC
      C_ACC_CODE = 0
      C_ACC_NAME
      C_ACC_ID
      C_COUNT
End Enum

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
         frm2.P_DOC_TYPE = "A111"
         frm2.P_DOC_ID = mAdjustId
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

Private Sub Form_Load()
   On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCOrg = New clsOrg

   Me.tag = SCREEN_ID
   
   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call initGrid
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   iDetailMode = Initial
   Call SetDetailMode(iDetailMode)
   
   Call SetDefaultUserOrg(mskOrg, txtOrgName, mCOrg)
   mskDate(0).text = gConstMskDate
   mskOrg.text = Format_Org(gUser.ORG_FULLCODE)
   If Not GetOrg_Acc(mCOrg, mskOrg, ALL_ORG) Then
      GoTo BEFORE_EXIT
   End If
   Call FillOrg
   
   optRefDoc(0).value = True
   Call OnClickAdjustType
   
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
   Set mCArray = Nothing
   Set mCOrg = Nothing
   Set frmACCS191 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitCtrlProperty()
   On Error GoTo ErrHandle

   Dim iTabIndex As Integer
   
   '' Header
   Call SetCtrlProperty(mskOrg, iTabIndex)
   Call SetCtrlProperty(cmdOrg, iTabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, iTabIndex, True)
   Call SetSmartTextBoxProperty(txtBookBankName, iTabIndex, True)
   Call SetCtrlProperty(mskDate(0), iTabIndex)
   Call SetCtrlProperty(cmdDate(0), iTabIndex)
   Call SetSmartTextBoxProperty(txtJ9No, iTabIndex, , eNumberOnly, 10, Align_Center)
   Call SetCtrlProperty(optRefDoc(0), iTabIndex)
   Call SetCtrlProperty(optRefDoc(1), iTabIndex)
   Call SetCtrlProperty(cboRecName, iTabIndex)
   cboRecName.Clone = gCboOfficer
   cboRecName.LockLevel = cbsOffice
   Call SetCtrlProperty(cboInsType, iTabIndex)
   Call SetSmartTextBoxProperty(txtRecPos, iTabIndex, , , 100)
   Call SetCtrlProperty(cboBudgetYear, iTabIndex)
   
   '' Detail 1
   Call SetCtrlProperty(grdData, iTabIndex)
   Call SetSmartTextBoxProperty(txtTotalAmt, iTabIndex, True)
   Call SetSmartTextBoxProperty(txtAccCode, iTabIndex, , , gMaxLengthAccCode)
   Call SetCtrlProperty(cmdAccount, iTabIndex)
   Call SetSmartTextBoxProperty(txtAccName, iTabIndex, True)
   Call SetSmartTextBoxProperty(txtExpName, iTabIndex, True)
   Call SetSmartTextBoxProperty(txtBudgetType, iTabIndex, True)
   Call SetSmartTextBoxProperty(txtBalance, iTabIndex, True, eCurrency, , Align_Right)
   Call SetSmartTextBoxProperty(txtAmount, iTabIndex, , eCurrency, , Align_Right, FORMAT_14_DIGIT)
   Call SetCtrlProperty(cmdAddList, iTabIndex)
   Call SetCtrlProperty(cmdEditList, iTabIndex)
   Call SetCtrlProperty(cmdDelList, iTabIndex)
   Call SetCtrlProperty(cmdSaveList, iTabIndex)
   Call SetCtrlProperty(cmdCancelList, iTabIndex)
   
   '' Detail 2
   Call SetSmartTextBoxProperty(txtFundCode, iTabIndex, True)
   Call SetSmartTextBoxProperty(txtAdjustAmt, iTabIndex, , eCurrency, , Align_Right, FORMAT_14_DIGIT)
   Call SetCtrlProperty(chkSendCenter, iTabIndex)
   Call SetCtrlProperty(mskDate(1), iTabIndex)
   Call SetCtrlProperty(cmdDate(1), iTabIndex)
   Call SetSmartTextBoxProperty(txtSendGF, iTabIndex, , eNumberOnly, 10, Align_Center)
   Call SetCtrlProperty(chkReceive, iTabIndex)
   Call SetCtrlProperty(mskDate(2), iTabIndex)
   Call SetCtrlProperty(cmdDate(2), iTabIndex)
   Call SetSmartTextBoxProperty(txtCenterRecGF, iTabIndex, , eNumberOnly, 10, Align_Center)
   Call SetCtrlProperty(cboCenterRecName, iTabIndex)
   cboCenterRecName.Clone = gCboOfficer
   cboCenterRecName.LockLevel = cbsOffice
   Call SetSmartTextBoxProperty(txtCenterRecPos, iTabIndex, , , 100)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
   On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชี", 27, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 26, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงบประมาณ", 22, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 17, jgexAlignRight)
   m_TotalWidth = 100
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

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

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         '' Header
         Call SetHeaderEnabled(False)

         '' Detail 1
         iDetailMode = Initial
         Call SetDetailMode(iDetailMode)
         
         '' Detail 2
         txtAdjustAmt.Locked = True
         chkSendCenter.Enabled = False
         Call OnClickSendCenter
         Call OnClickReceive
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case Ready
         '' Header
         Call SetHeaderEnabled(False)
         
         '' Detail 1
         iDetailMode = Initial
         Call SetDetailMode(iDetailMode)
         
         '' Detail 2
         txtAdjustAmt.Locked = True
         chkSendCenter.Enabled = False
         Call OnClickSendCenter
         Call OnClickReceive
         
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
         
      Case Add
         '' Header
         Call SetHeaderEnabled(True)
         
         '' Detail 1
         iDetailMode = Ready
         Call SetDetailMode(iDetailMode)
         
         '' Detail 2
         txtAdjustAmt.Locked = False
         chkSendCenter.Enabled = (mCOrg.ORG_CENTER = FLAG_N And cboInsType.text = CONST_COMBO_ADD_STORE)
         Call OnClickSendCenter
         Call OnClickReceive
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case Edit
         '' Header
         Call SetHeaderEnabled(True)
         
         '' Detail 1
         iDetailMode = Ready
         Call SetDetailMode(iDetailMode)
         
         '' Detail 2
         txtAdjustAmt.Locked = False
         chkSendCenter.Enabled = (mCOrg.ORG_CENTER = FLAG_N And cboInsType.text = CONST_COMBO_ADD_STORE)
         Call OnClickSendCenter
         Call OnClickReceive
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle
   
   Select Case (ScrMode)
      Case Initial:
         grdData.Enabled = True
         txtAccCode.Locked = True
         cmdAccount.Enabled = False
         txtAmount.Locked = True
         cmdAddList.Visible = False
         cmdEditList.Visible = False
         cmdDelList.Visible = False
         cmdSaveList.Visible = False
         cmdCancelList.Visible = False

      Case Ready:
         Dim blnHaveData As Boolean
         
         blnHaveData = (grdData.Rowcount > 0)
         grdData.Enabled = True
         txtAccCode.Locked = Not blnHaveData
         cmdAccount.Enabled = blnHaveData
         txtAmount.Locked = Not blnHaveData
         cmdAddList.Visible = True
         cmdAddList.Enabled = True
         cmdEditList.Visible = True
         cmdDelList.Visible = True
         cmdEditList.Enabled = blnHaveData
         cmdDelList.Enabled = blnHaveData
         cmdSaveList.Visible = False
         cmdCancelList.Visible = False
         
      Case Add:
         grdData.Enabled = False
         txtAccCode.Locked = False
         cmdAccount.Enabled = True
         txtAmount.Locked = False
         cmdAddList.Visible = True
         cmdAddList.Enabled = False
         cmdEditList.Visible = False
         cmdDelList.Visible = False
         cmdSaveList.Visible = True
         cmdSaveList.Enabled = True
         cmdCancelList.Visible = True
         cmdCancelList.Enabled = True
         
      Case Edit:
         grdData.Enabled = False
         txtAccCode.Locked = False
         cmdAccount.Enabled = True
         txtAmount.Locked = False
         cmdAddList.Visible = False
         cmdEditList.Visible = False
         cmdDelList.Visible = False
         cmdSaveList.Visible = True
         cmdSaveList.Enabled = True
         cmdCancelList.Visible = True
         cmdCancelList.Enabled = True
'         chkSendCenter.Enabled = (mCOrg.ORG_CENTER = FLAG_N And cboInsType.text = CONST_COMBO_ADD_STORE And optRefDoc(0).value = check)
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetHeaderEnabled(pData As Boolean)
On Error GoTo ErrHandle

   mskDate(0).Enabled = pData
   cmdDate(0).Enabled = pData
   txtJ9No.Locked = Not pData
   optRefDoc(0).Enabled = pData And (iMode = Add)
   optRefDoc(1).Enabled = pData And (iMode = Add)
   cboRecName.Enabled = pData
   txtRecPos.Locked = Not pData
   cboInsType.Enabled = pData And (iMode = Add)
   cboBudgetYear.Enabled = pData And (iMode = Add)
   
   If gUser.ORG_CENTER = "Y" Then
      mskOrg.Enabled = pData And (iMode = Add)
      cmdOrg.Enabled = pData And (iMode = Add)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHeaderEnabled")
   Err.Raise gErrhandler.LastErrNo, "SetHeaderEnabled", gErrhandler.LastErrMsg
End Sub

Private Sub OnClickAdjustType()
   On Error GoTo ErrHandle
   
   If optRefDoc(0).value Then
        cboInsType.Clear
        cboInsType.AddItem (CONST_COMBO_ADD_EXPENSE_CARD)
        cboInsType.AddItem (CONST_COMBO_ADD_STORE)
        
   ElseIf optRefDoc(1).value Then
        cboInsType.Clear
        cboInsType.AddItem (CONST_COMBO_DEL_EXPENSE_CARD)
        cboInsType.AddItem (CONST_COMBO_DEL_STORE)
   End If
   
   Call OnClickInsType
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnClickAdjustType")
   Err.Raise gErrhandler.LastErrNo, "OnClickAdjustType", gErrhandler.LastErrMsg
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

Private Sub mskOrg_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearOrg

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

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   mOldOrgId = mskOrg.tag
   If Not GetOrg_Acc(mCOrg, mskOrg, ALL_ORG) Then
      mskOrg.text = gConstOrgAddressFormat
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call FillOrg
   Call mskOrg_GotFocus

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

Private Sub cmdOrg_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mOldOrgId = mskOrg.tag
   
   If Not OnCmdOrgClick(mskOrg, txtOrgName, mCOrg, ALL_ORG) Then GoTo BEFORE_EXIT
   Call FillOrg

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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
   
   mLock.UnlockUI
   With mskDate(Index)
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

Private Sub OptRefDoc_Click(Index As Integer)
   On Error GoTo ErrHandle

   If iMode <> Add And iMode <> Edit Then
      GoTo BEFORE_EXIT
   End If
   
   Call OnClickAdjustType
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRefDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecName_Change()
   On Error GoTo ErrHandle

   txtRecPos.text = cboRecName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecName_Click()
   On Error GoTo ErrHandle

   txtRecPos.text = cboRecName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboInsType_Change()
On Error GoTo ErrHandle

   Call OnClickInsType
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboInsType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboInsType_Click()
On Error GoTo ErrHandle

   Call OnClickInsType
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboInsType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnClickInsType()
   On Error GoTo ErrHandle

   If cboInsType.text = "" Then
        fraDetail(0).Visible = False
        fraDetail(1).Visible = False
   ElseIf (cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD) Or (cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD) Then
        fraDetail(0).Visible = True
        fraDetail(1).Visible = False
   Else
        fraDetail(0).Visible = False
        fraDetail(1).Visible = True
   End If
   
   If cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD _
   Or cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD Then
      lblBudgetYear.Visible = True
      cboBudgetYear.Visible = True
   Else
      lblBudgetYear.Visible = False
      cboBudgetYear.Visible = False
   End If
   
   Call ClearAllDetail
   chkSendCenter.Enabled = (mCOrg.ORG_CENTER = FLAG_N And cboInsType.text = CONST_COMBO_ADD_STORE)
   Call OnClickSendCenter
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnClickInsType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnClickBudgetYear

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_click")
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

   Call OnClickBudgetYear

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillDetail
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_Change()
  On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearAcc
  
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_Keypress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtAccCode.text)) = 0 Then GoTo BEFORE_EXIT
   
   If Not ValidateBudgetYear Then GoTo BEFORE_EXIT
   
   If Not LoadACC Then
      mLock.UnlockUI
      If txtAccCode.Visible And txtAccCode.Enabled Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadGetExp(True) Then
      mLock.UnlockUI
      If txtAccCode.Visible And txtAccCode.Enabled Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If txtBudgetType.text = CONST_BUDGET_TYPE_P Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
   ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_O Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
   ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_I Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
   ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_H Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
   ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_E Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
   End If
   
   mLock.UnlockUI
   
   If txtAmount.Enabled And txtAmount.Visible Then
      txtAmount.SetFocus
   End If
         
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccount_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS522
   Dim sOrgCode As String

   Set frm = New frmACCS522

   If Not cboBudgetYear.text = "" Then
      frm.BUDGET_YEAR = cboBudgetYear.text
      frm.Show vbModal

      If Not frm.SelectCancel Then
         txtAccCode.text = frm.gAcc_code
         txtAccName.text = frm.gAcc_name
         mAccountId = frm.gAcc_id
            
         If Not LoadGetExp(True) Then GoTo BEFORE_EXIT
            
         If txtBudgetType.text = CONST_BUDGET_TYPE_P Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_O Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_I Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_H Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
         ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_E Then
            txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
         End If
   
         mLock.UnlockUI
         If txtAmount.Enabled Then txtAmount.SetFocus
      End If
   Else
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, lblBudgetYear.Caption, "โปรดเลือก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   End If
   
   Unload frm
   Set frm = Nothing
  
BEFORE_EXIT:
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

Private Sub cmdAddList_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iDetailMode = Add
   Call SetDetailMode(iDetailMode)
   Call ClearDetail
   
   If txtAccCode.Visible And txtAccCode.Enabled Then
      mLock.UnlockUI
      txtAccCode.SetFocus
   End If
   
BEFORE_EXIT:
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

Private Sub cmdEditList_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim iRow As Integer
   
   iRow = grdData.row
   mAccountId = mCArray(grdData.row, COL.C_ACC_ID)
   
   If Not ValidateDetail(VALIDATE_UPDATE) Then GoTo BEFORE_EXIT
   If Not EditDetailToGrid Then GoTo BEFORE_EXIT
   
   grdData.row = iRow
   Call calTotalAMT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelList_Click()
On Error GoTo ErrHandle

   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการปรับยอด"), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT
            
   mCArray.Remove grdData.row
   mCGridEX.Rebind
   
   iDetailMode = Ready
   Call SetDetailMode(iDetailMode)
   Call calTotalAMT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateDetail(VALIDATE_INSERT) Then GoTo BEFORE_EXIT
   If Not AddDetailToGrid Then GoTo BEFORE_EXIT
   
   Call ClearDetail
   
   If txtAccCode.Visible = True And txtAccCode.Enabled = True Then
      mLock.UnlockUI
      txtAccCode.SetFocus
   End If
   
BEFORE_EXIT:
   Call calTotalAMT
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelList_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
        
   iDetailMode = Ready
      
   Call SetDetailMode(iDetailMode)
   Call ClearDetail
   Call calTotalAMT
   Call FillDetail
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkSendCenter_Click()
   On Error GoTo ErrHandle

   Call OnClickSendCenter
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkSendCenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnClickSendCenter()
   On Error GoTo ErrHandle
   
   Dim blnEnableSendCenter As Boolean
   Dim blnEnableReceiveCenter As Boolean
   
   blnEnableSendCenter = (mCOrg.ORG_CENTER = FLAG_N And chkSendCenter.value)
   blnEnableReceiveCenter = (mCOrg.ORG_CENTER = FLAG_N And chkSendCenter.value)
   
   lblDate(1).ForeColor = IIf(blnEnableSendCenter, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   mskDate(1).Enabled = blnEnableSendCenter And (iMode = Add Or iMode = Edit)
   cmdDate(1).Enabled = blnEnableSendCenter And (iMode = Add Or iMode = Edit)
   lblSendGF.ForeColor = IIf(blnEnableSendCenter, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   txtSendGF.Enabled = blnEnableSendCenter And (iMode = Add Or iMode = Edit)
   
   chkReceive.Enabled = blnEnableReceiveCenter And (iMode = Add Or iMode = Edit)
   Call OnClickReceive
   If Not blnEnableSendCenter Then
      Call ClearSendCenter
   End If
   If Not blnEnableReceiveCenter Then
      Call ClearReceiveCenter(True)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnClickSendCenter")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkReceive_Click()
   On Error GoTo ErrHandle

   Call OnClickReceive
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkReceive_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnClickReceive()
   On Error GoTo ErrHandle
   
   Dim blnEnableReceiveCenter As Boolean

   blnEnableReceiveCenter = (chkReceive.value)
   
   lblDate(2).ForeColor = IIf(blnEnableReceiveCenter, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   mskDate(2).Enabled = blnEnableReceiveCenter And (iMode = Add Or iMode = Edit)
   cmdDate(2).Enabled = blnEnableReceiveCenter And (iMode = Add Or iMode = Edit)
   lblCenterRecGF.ForeColor = IIf(blnEnableReceiveCenter, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   txtCenterRecGF.Enabled = blnEnableReceiveCenter And (iMode = Add Or iMode = Edit)
   lblCenterRecName.ForeColor = IIf(blnEnableReceiveCenter, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   cboCenterRecName.Enabled = blnEnableReceiveCenter And (iMode = Add Or iMode = Edit)
   lblCenterRecPos.ForeColor = IIf(blnEnableReceiveCenter, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   txtCenterRecPos.Enabled = blnEnableReceiveCenter And (iMode = Add Or iMode = Edit)
   
   If Not blnEnableReceiveCenter Then
      Call ClearReceiveCenter
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnClickReceive")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCenterRecName_Change()
   On Error GoTo ErrHandle

   Call cboCenterRecName_Click
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCenterRecName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCenterRecName_Click()
   On Error GoTo ErrHandle

   txtCenterRecPos.text = cboCenterRecName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCenterRecName_Click")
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
   
   Call ClearScreen
   
   mskDate(0).text = gConstMskDate
   mskOrg.text = Format_Org(gUser.ORG_FULLCODE)
   If Not GetOrg_Acc(mCOrg, mskOrg, ALL_ORG) Then
      GoTo BEFORE_EXIT
   End If
   Call FillOrg
   
   optRefDoc(0).value = True
   Call OnClickAdjustType
   
   iMode = Add
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI
   If mskOrg.Visible And mskOrg.Enabled Then
      mskOrg.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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
   
   iMode = Edit
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   iDetailMode = Ready
   Call SetDetailMode(iDetailMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT
         
   If Not DeleteData Then GoTo BEFORE_EXIT
   Call ClearScreen
   
   iMode = Initial
   iDetailMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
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
   
   Dim frm As frmACCS191s
   Dim sOrgCode As String
   Dim i As Long

   Set frm = New frmACCS191s

   frm.P_ORG_ID = gUser.ORG_ID
   Load frm
   
   frm.Show vbModal
   If Not frm.SelectCancel Then
      mAdjustId = frm.P_ADJUST_ID
      
      Call GetData
      
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetLocalMode(iMode)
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If iMode = Edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   ElseIf iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   End If
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   iDetailMode = Initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(iDetailMode)
   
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
      Call ClearScreen
      
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetLocalMode(Initial)
      
   ElseIf iMode = Edit Then
      Call ClearScreen
   
      If Not GetData Then GoTo BEFORE_EXIT
      
      iMode = Ready
      Call SetMode(Me, Ready)
      Call SetLocalMode(Ready)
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

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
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

Private Sub FillOrg()
   On Error GoTo ErrHandle
   
   mskOrg.tag = mCOrg.ORG_ID
   txtOrgName.text = mCOrg.Org_Name
   Call FillBookBank
   Call FillBudgetYear
   txtFundCode.text = mCOrg.FUND_CODE

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillOrg")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillBookBank()
   On Error GoTo ErrHandle
   
   Call GetBookBank
   txtBookBankName.text = mBookBankName
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillBookBank")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillBudgetYear()
   On Error GoTo ErrHandle
   
   Dim blnOrgNotChange As Boolean
   blnOrgNotChange = (mCOrg.ORG_ID = mOldOrgId)
   
   If mCOrg.ORG_CENTER = FLAG_Y Then
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID, , blnOrgNotChange)
   Else
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID, , blnOrgNotChange)
   End If
   
   mBudgetYear = cboBudgetYear.text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillBudgetYear")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillDetail()
   On Error GoTo ErrHandle

   If grdData.row = 0 Then GoTo BEFORE_EXIT
   
   txtAccCode.text = mCArray(grdData.row, COL.C_ACC_CODE)
   txtAccName.text = mCArray(grdData.row, COL.C_ACC_NAME)
   txtExpName.text = mCArray(grdData.row, COL.C_EXP_NAME)
   txtAmount.text = mCArray(grdData.row, COL.C_ADJUST_AMT)
   txtBudgetType.text = mCArray(grdData.row, COL.C_BUDGET_TYPE)
   txtBalance.text = mCArray(grdData.row, COL.C_BALANCE_AMT)
   
   mAccountId = mCArray(grdData.row, COL.C_ACC_ID)
   mExpId = mCArray(grdData.row, COL.C_EXP_ID)
   mExpDetailId = mCArray(grdData.row, COL.C_EXP_D_ID)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearOrg()
   On Error GoTo ErrHandle
   
   Set mCOrg = New clsOrg
   mskOrg.tag = ""
   mOldOrgId = ""
   txtOrgName.text = ""
   
   mBookBankId = ""
   mBookBankName = ""
   txtBookBankName.text = ""
   
   txtFundCode.text = ""
   cboInsType.listindex = -1
   cboBudgetYear.listindex = -1
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearOrg")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearScreen()
   On Error GoTo ErrHandle
   
   mskOrg.text = gConstOrgFormat
   Call ClearOrg
   mskDate(0).text = gConstMskDate
   txtJ9No.text = ""
   optRefDoc(0).value = True
   
   cboRecName.Clear
   cboRecName.Clone = gCboOfficer
   cboRecName.LockLevel = cbsOffice
   
   txtRecPos.text = ""
   cboInsType.Clear
   cboBudgetYear.Clear
   
   mCArray.Clear
   mCGridEX.Rebind
   txtTotalAmt.text = ""
   Call ClearDetail
   txtFundCode.text = ""
   txtAdjustAmt.text = ""
   chkSendCenter.value = False
   Call ClearSendCenter
   Call ClearReceiveCenter
   
   txtCreateDate.text = ""
   txtCreateUser.text = ""
   txtUpdateDate.text = ""
   txtUpdateUser.text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearAllDetail()
   On Error GoTo ErrHandle
   
   mCArray.Clear
   mCGridEX.Rebind
   txtTotalAmt.text = ""
   Call ClearDetail
   
   txtFundCode.text = mCOrg.FUND_CODE
   txtAdjustAmt.text = ""
   chkSendCenter.value = False
   Call ClearSendCenter
   Call ClearReceiveCenter
   
   If iMode = Add Or iMode = Edit Then
      iDetailMode = Ready
   Else
      iDetailMode = Initial
   End If
   Call SetDetailMode(iDetailMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearDetail()
   On Error GoTo ErrHandle
   
   txtAccCode.text = ""
   Call ClearAcc
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearAcc()
   On Error GoTo ErrHandle
   
   mAccountId = ""
   txtAccName.text = ""
   txtExpName.text = ""
   txtBudgetType.text = ""
   txtBalance.text = ""
   txtAmount.text = ""
   
   mExpId = ""
   mExpDetailId = ""
   mExpSelectedRow = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAcc")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearSendCenter()
   On Error GoTo ErrHandle
   
   mskDate(1).text = gConstMskDate
   txtSendGF.text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSendCenter")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearReceiveCenter(Optional blnClearAll As Boolean = False)
   On Error GoTo ErrHandle
   
   If blnClearAll Then
      chkReceive.value = False
   End If
   mskDate(2).text = gConstMskDate
   txtCenterRecGF.text = ""
   
   cboCenterRecName.Clear
   cboCenterRecName.Clone = gCboOfficer
   cboCenterRecName.LockLevel = cbsOffice
   
   txtCenterRecPos.text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSendCenter")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnClickBudgetYear()
On Error GoTo ErrHandle

   If mBudgetYear = cboBudgetYear.text Then GoTo BEFORE_EXIT
   
   If iMode = Add Or iMode = Edit Or iMode = Initial Then
      If iMode = Add Or iMode = Edit Then
         If AskClearField Then
            cboBudgetYear.listindex = mIndexCboBudgetYear
            GoTo BEFORE_EXIT
         End If
      End If

      Call ClearDetail
      
      mBudgetYear = cboBudgetYear.text
      mIndexCboBudgetYear = cboBudgetYear.listindex
      
      If mCArray.ItemCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      
      Call calTotalAMT
      
      iDetailMode = Ready
      Call SetDetailMode(iDetailMode)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnClickBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "OnClickBudgetYear", gErrhandler.LastErrMsg
End Sub

Private Function AskClearField() As Boolean
   On Error GoTo ErrHandle

   If Not MsgBox("ข้อมูลรายละเอียดการปรับยอดจะถูกล้าง" & _
                  vbNewLine & _
                  "ต้องการแก้ไขปีงบประมาณหรือไม่", _
                  vbYesNo + vbQuestion + vbDefaultButton2, _
                  MSG_TITLE_QUESTION) = vbNo Then
      AskClearField = False
   Else
      AskClearField = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AskClearField")
   Err.Raise gErrhandler.LastErrNo, "AskClearField", gErrhandler.LastErrMsg
End Function

Private Sub calTotalAMT()
   On Error GoTo ErrHandle
   
   Dim i As Long
   Dim dTmpAmount As Double

   For i = 0 To grdData.Rowcount - 1
      dTmpAmount = dTmpAmount + val(UnFormat_Number(mCArray(i + 1, COL.C_ADJUST_AMT)))
   Next i
   
   If dTmpAmount > 0 Then
      txtTotalAmt.text = Format_Number(dTmpAmount)
   Else
      txtTotalAmt.text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_List")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function AddDetailToGrid() As Boolean
   On Error GoTo ErrHandle

   AddDetailToGrid = False
   
   Dim pData(COL.C_COUNT) As String
   
   pData(COL.C_ACC_CODE) = Trim$(txtAccCode.text)
   pData(COL.C_ACC_NAME) = Trim$(txtAccName.text)
   pData(COL.C_EXP_NAME) = Trim$(txtExpName.text)
   pData(COL.C_BUDGET_TYPE) = Trim$(txtBudgetType.text)
   pData(COL.C_ADJUST_AMT) = Trim$(txtAmount.text)
   pData(COL.C_BALANCE_AMT) = Trim$(txtBalance.text)
   pData(COL.C_ACC_ID) = mAccountId
   pData(COL.C_EXP_ID) = mExpId
   pData(COL.C_EXP_D_ID) = mExpDetailId
   
   mCArray.Add pData
   mCGridEX.Rebind
   
   AddDetailToGrid = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDetailToGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function EditDetailToGrid() As Boolean
   On Error GoTo ErrHandle
   
   EditDetailToGrid = False
   
   mCArray(grdData.row, COL.C_ACC_ID) = mAccountId
   mCArray(grdData.row, COL.C_ACC_CODE) = Trim$(txtAccCode.text)
   mCArray(grdData.row, COL.C_ACC_NAME) = Trim$(txtAccName.text)
   mCArray(grdData.row, COL.C_EXP_NAME) = Trim$(txtExpName.text)
   mCArray(grdData.row, COL.C_ADJUST_AMT) = Trim$(txtAmount.text)
   mCArray(grdData.row, COL.C_BUDGET_TYPE) = Trim$(txtBudgetType.text)
   mCArray(grdData.row, COL.C_BALANCE_AMT) = Trim$(txtBalance.text)
   
   mCArray(grdData.row, COL.C_ACC_ID) = mAccountId
   mCArray(grdData.row, COL.C_EXP_ID) = mExpId
   mCArray(grdData.row, COL.C_EXP_D_ID) = mExpDetailId
   
   mCGridEX.Rebind
   
   EditDetailToGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditDetailToGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function ShowLookUpJournal() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim i As Long
   Dim adjustAmt As Double
   Dim adjustType As String
   Dim whereType As String
   Dim budgetYear As String
        
   If optRefDoc(0).value Then
        adjustType = "I"
   Else
        adjustType = "D"
   End If
   
   If cboInsType.text = CONST_COMBO_ADD_STORE Or cboInsType.text = CONST_COMBO_DEL_STORE Then
        whereType = "B"
        adjustAmt = StrToDbl(txtAdjustAmt.text)
   Else
        whereType = "E"
        adjustAmt = StrToDbl(txtTotalAmt.text)
   End If
      
    If Trim$(mskDate(0).text) <> gConstMskDate Then
        budgetYear = GetBudgetYear(mskDate(0).text)
    End If
    
   Set mClsJournal = New clsAccJournal
   
   mClsJournal.Initialize (A1_LstAdjustBankBalanceJR)
   
   Call mClsJournal.AddHeader(budgetYear, gUser.ORG_ID, "", "", "", "")

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", mCOrg.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mBookBankId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJUST_DATE", DateDMY2YMD(mskDate(0).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJUST_TYPE", adjustType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WHERE_TYPE", whereType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "J9_NO", txtJ9No.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOT_ADJUST_AMT", adjustAmt) Then GoTo BEFORE_EXIT
   
   If mskDate(1).text <> gConstMskDate Then
     If Not SASDAddVar(gSaSc, pSASD, "SEND_DATE", DateDMY2YMD(mskDate(1).text)) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(2).text <> gConstMskDate Then
     If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", DateDMY2YMD(mskDate(2).text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not mClsJournal.AddVar_A1_LstAdjustBankBalanceJR(pSASD) Then GoTo BEFORE_EXIT
   
   If Not mClsJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   
   ShowLookUpJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowLookupJournal")
   Err.Raise gErrhandler.LastErrNo, "ShowLookupJournal", gErrhandler.LastErrMsg
End Function

Private Function ValidateBudgetYear() As Boolean
   On Error GoTo ErrHandle
   
   ValidateBudgetYear = False

   If cboBudgetYear.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateBudgetYear = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "ValidateBudgetYear", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail(Mode As enum_ValidateType) As Boolean
   On Error GoTo ErrHandle
   
   Dim i As Long
   
   ValidateDetail = False

   If Trim$(txtAccCode.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAccCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccCode.Visible = True And txtAccCode.Enabled = True Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadACC Then
      mLock.UnlockUI
      If txtAccCode.Visible And txtAccCode.Enabled Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadGetExp() Then
      mLock.UnlockUI
      If txtAccCode.Visible And txtAccCode.Enabled Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If txtBudgetType.text = CONST_BUDGET_TYPE_P Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
   ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_O Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
   ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_I Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
   ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_H Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
   ElseIf txtBudgetType.text = CONST_BUDGET_TYPE_E Then
      txtBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
   End If
   
   If mAccountId = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccCode.Visible = True And txtAccCode.Enabled = True Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtAmount.text) <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAmount.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAmount.Visible = True And txtAmount.Enabled = True Then txtAmount.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD Then
      Dim dblAdjustAmt As Double
      Dim dblBalanceAmt As Double
      dblAdjustAmt = CDbl(Unformat_Money(txtAmount.text))
      dblBalanceAmt = CDbl(Unformat_Money(txtBalance.text))
      If dblAdjustAmt > dblBalanceAmt Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblAmount.Caption), "จำนวนเงินที่ปรับยอดต้องไม่มากกว่างบประมาณคงเหลือ", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAmount.Visible = True And txtAmount.Enabled = True Then txtAmount.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Mode = VALIDATE_INSERT Then
      If Not ChkDupGridData(mCArray, mExpDetailId, grdData.ItemCount + 1, COL.C_EXP_D_ID) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "รายละเอียดค่าใช้จ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAccCode.Visible And txtAccCode.Enabled Then
            txtAccCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf Mode = VALIDATE_UPDATE Then
      If Not ChkDupGridData(mCArray, mExpDetailId, grdData.row, COL.C_EXP_D_ID) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "รายการค่าใช้จ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAccCode.Visible And txtAccCode.Enabled Then
            txtAccCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle
   
   ValidateData = False

   If Not Validate_Org(mskOrg, True, "หน่วยงาน") Then
      mLock.UnlockUI
      With mskOrg
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If mskOrg.tag = "" Then
      If Not GetOrg_Acc(mCOrg, mskOrg, ALL_ORG) Then
         mskOrg.text = gConstOrgAddressFormat
         mLock.UnlockUI
         If mskOrg.Visible And mskOrg.Enabled Then
            mskOrg.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      Call FillOrg
   End If
   
   
   If Not Validate_Date(mskDate(0).text, True, , lblDate(0).Caption) Then
      mLock.UnlockUI
      With mskDate(0)
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtJ9No.text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblJ9No.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      With txtJ9No
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If Not optRefDoc(0).value And Not optRefDoc(1).value Then
      Call MsgBox(GetMsg(Missing_Data, lblRefDoc.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      With optRefDoc(0)
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If cboRecName.text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblRecName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      With cboRecName
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If cboInsType.text = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblInsType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      With cboInsType
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRecPos.text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblRecPos.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      With txtRecPos
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD _
   Or cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD Then
      If Not ValidateBudgetYear Then
         GoTo BEFORE_EXIT
      End If
      If grdData.Rowcount = 0 Then
         Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายการปรับยอด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         With cmdAddList
            If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      End If
      
   Else
      If UnFormat_Number(txtAdjustAmt.text) <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblAdjustAmt.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         With txtAdjustAmt
            If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      End If
      If chkSendCenter.value Then
         If Not Validate_Date(mskDate(1).text, True, , lblDate(1).Caption) Then
            mLock.UnlockUI
            With mskDate(1)
               If .Visible And .Enabled Then .SetFocus
            End With
            GoTo BEFORE_EXIT
         End If
         
         If Trim$(txtSendGF.text) = "" Then
            Call MsgBox(GetMsg(Missing_Data, lblSendGF.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            With txtSendGF
               If .Visible And .Enabled Then .SetFocus
            End With
            GoTo BEFORE_EXIT
         End If
         
         If chkReceive.value Then
            If Not Validate_Date(mskDate(2).text, True, , lblDate(2).Caption) Then
               mLock.UnlockUI
               With mskDate(2)
                  If .Visible And .Enabled Then .SetFocus
               End With
               GoTo BEFORE_EXIT
            End If
            
            If Trim$(txtCenterRecGF.text) = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblCenterRecGF.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               With txtCenterRecGF
                  If .Visible And .Enabled Then .SetFocus
               End With
               GoTo BEFORE_EXIT
            End If
            
            If cboCenterRecName.text = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblCenterRecName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               With cboCenterRecName
                  If .Visible And .Enabled Then .SetFocus
               End With
               GoTo BEFORE_EXIT
            End If
            
            If Trim$(txtCenterRecPos.text) = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblCenterRecPos.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               With txtCenterRecPos
                  If .Visible And .Enabled Then .SetFocus
               End With
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If

   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   Call cls.AddCombo(cboRecName)
   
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

Private Function GetBookBank() As Boolean
   On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim i As Long
   Dim lngRowCount As Long
   Dim sServiceName As String
   Dim cls As clsPipeData

   GetBookBank = False

   sServiceName = "A5_LstBookBankCbo"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SRH_OPTION", "A") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, lngRowCount, COL_BOOK_BANK.count, lngSout)
   Call cls.SetValue(COL_BOOK_BANK.BOOK_BANK_ID, "BOOK_BANK_ID")
   Call cls.SetValue(COL_BOOK_BANK.BOOK_BANK_NAME, "BOOK_BANK_NAME")
   
   mBookBankId = cls.GetValue(COL_BOOK_BANK.BOOK_BANK_ID)
   mBookBankName = cls.GetValue(COL_BOOK_BANK.BOOK_BANK_NAME)

   GetBookBank = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetBookBank")
   Err.Raise gErrhandler.LastErrNo, "GetBookBank", gErrhandler.LastErrMsg
End Function

Private Function LoadGetExp(Optional bShowLookup As Boolean) As Boolean
   On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim iRowCount As Long
   Dim sData As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sExpId As String
   
   Dim frm As frmACCS184
   Dim lngSelectedRow As Long

   LoadGetExp = False
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTIONS", "B") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ACC_ID", mAccountId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BRANCH_BUDGET_FLAG", CStr(IIf(mCOrg.ORG_CENTER = FLAG_N, FLAG_Y, ""))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EXP_ID", sExpId) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstExpenseMoney", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   iRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   If mExpSelectedRow = 0 Then
      lngSelectedRow = 1
   Else
      lngSelectedRow = mExpSelectedRow
   End If
   
   If bShowLookup Or (Trim$(mExpDetailId) = "") Then
      If iRowCount > 1 Then
         Set frm = New frmACCS184
         Load frm
         
            frm.init (lngSout)
            frm.Show vbModal
            
            If Not frm.P_SELECTED Then GoTo BEFORE_EXIT
            
            lngSelectedRow = frm.P_SELECTED_ROW
            mExpSelectedRow = lngSelectedRow
            
         Unload frm
      Else
         lngSelectedRow = iRowCount
         mExpSelectedRow = lngSelectedRow
      End If
   End If
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, iRowCount, COL_EXP.C_COUNT, lngSout)
   Call cls.SetValue(COL_EXP.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL_EXP.C_AVI_MONEY, "AVAILABLE_BALANCE")
   Call cls.SetValue(COL_EXP.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(COL_EXP.C_EXP_D_ID, "EXP_D_ID")
   Call cls.SetValue(COL_EXP.C_BUDGET_TYPE, "BUDGET_TYPE")
   If bShowLookup Or mExpSelectedRow > 0 Then
      For i = 0 To lngSelectedRow - 1
         txtExpName.text = cls.GetValue(COL_EXP.C_EXP_NAME)
         txtBalance.text = Format_Money(cls.GetValue(COL_EXP.C_AVI_MONEY))
         txtBudgetType.text = cls.GetValue(COL_EXP.C_BUDGET_TYPE)
         mExpId = cls.GetValue(COL_EXP.C_EXP_ID)
         mExpDetailId = cls.GetValue(COL_EXP.C_EXP_D_ID)
         txtExpName.id = mExpId
      Next i
   Else
      If iRowCount > 1 Then
         For i = 0 To iRowCount
            txtExpName.text = cls.GetValue(COL_EXP.C_EXP_NAME)
            txtBalance.text = Format_Money(cls.GetValue(COL_EXP.C_AVI_MONEY))
            txtBudgetType.text = cls.GetValue(COL_EXP.C_BUDGET_TYPE)
            mExpId = cls.GetValue(COL_EXP.C_EXP_ID)
            mExpDetailId = cls.GetValue(COL_EXP.C_EXP_D_ID)
            txtExpName.id = mExpId
            If mExpDetailId = mCArray(grdData.row, COL.C_EXP_D_ID) Then Exit For
         Next i
      Else
            txtExpName.text = cls.GetValue(COL_EXP.C_EXP_NAME)
            txtBalance.text = Format_Money(cls.GetValue(COL_EXP.C_AVI_MONEY))
            txtBudgetType.text = cls.GetValue(COL_EXP.C_BUDGET_TYPE)
            mExpId = cls.GetValue(COL_EXP.C_EXP_ID)
            mExpDetailId = cls.GetValue(COL_EXP.C_EXP_D_ID)
            txtExpName.id = mExpId
      End If
   End If
   's_UPDATE_USER = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   's_UPDATE_DATETIME = SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME")

   LoadGetExp = True
   
BEFORE_EXIT:
   Set frm = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Set frm = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetExp")
   Err.Raise gErrhandler.LastErrNo, "LoadGetExp", gErrhandler.LastErrMsg
End Function

Private Function LoadACC() As Boolean
   On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim pData() As String
   Dim iRowCount As Long
   Dim i As Long
   Dim cls As clsPipeData

   LoadACC = False
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ACC_CODE", Trim$(txtAccCode.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstAccountLookup", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , , "รหัสบัญชี") Then GoTo BEFORE_EXIT
   
   iRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, iRowCount, COL_ACC.C_COUNT, lngSout)
   Call cls.SetValue(COL_ACC.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL_ACC.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL_ACC.C_ACC_NAME, "ACC_NAME")
   
   txtAccCode.text = cls.GetValue(COL_ACC.C_ACC_CODE)
   mAccountId = cls.GetValue(COL_ACC.C_ACC_ID)
   txtAccName.text = cls.GetValue(COL_ACC.C_ACC_NAME)

   LoadACC = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadACC")
   Err.Raise gErrhandler.LastErrNo, "LoadACC", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
   On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim pData() As String
   Dim iRowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sAdjustType As String
   Dim sWhereType As String
   Dim sBudgetYear As String
   Dim sTotalAmt As String
   Dim sSendFlag As String
   Dim sSendDate As String
   Dim sSendGfNo As String
   Dim sReceiveFlag As String
   Dim sReceiveDate As String
   Dim sReceiveGfNo As String
   Dim sReceiveName As String
   Dim sReceivePos As String
   Dim sExpId As String
   Dim sExpDetailId As String
   Dim sAccountId As String
   Dim sAdjustAmt As String
   
   sAdjustType = IIf(optRefDoc(0).value, "I", "D")
   If cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD Or cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD Then
      sWhereType = "E"
      sBudgetYear = cboBudgetYear.text
      sTotalAmt = UnFormat_Number(txtTotalAmt.text)
   Else
      sWhereType = "B"
      sTotalAmt = UnFormat_Number(txtAdjustAmt.text)
      sSendFlag = IIf(chkSendCenter.value, FLAG_Y, FLAG_N)
      sSendDate = DateDMY2YMD(mskDate(1).text)
      sSendGfNo = Trim$(txtSendGF.text)
      sReceiveFlag = IIf(chkReceive.value, FLAG_Y, FLAG_N)
      sReceiveDate = DateDMY2YMD(mskDate(2).text)
      sReceiveGfNo = Trim$(txtCenterRecGF.text)
      sReceiveName = cboCenterRecName.text
      sReceivePos = Trim$(txtCenterRecPos.text)
   End If

   InsertData = False
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BOOK_BANK_ID", mBookBankId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ADJUST_DATE", DateDMY2YMD(mskDate(0).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "J9_NO", Trim$(txtJ9No.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ADJUST_TYPE", sAdjustType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "WHERE_TYPE", sWhereType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EXP_BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECORDER_NAME", cboRecName.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECORDER_POS", txtRecPos.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_ADJUST_AMT", sTotalAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SEND_FLAG", sSendFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SEND_DATE", sSendDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SEND_GF_NO", sSendGfNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_FLAG", sReceiveFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", sReceiveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_GF_NO", sReceiveGfNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", sReceiveName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", sReceivePos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD Or cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD Then
      If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", grdData.Rowcount) Then GoTo BEFORE_EXIT
      For i = 0 To grdData.Rowcount - 1
         sExpId = mCArray(i + 1, COL.C_EXP_ID)
         sExpDetailId = mCArray(i + 1, COL.C_EXP_D_ID)
         sAccountId = mCArray(i + 1, COL.C_ACC_ID)
         sAdjustAmt = UnFormat_Number(mCArray(i + 1, COL.C_ADJUST_AMT))
   
         If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_ID", sExpId, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_D_ID", sExpDetailId, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "ACC_ID", sAccountId, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "ADJUST_AMT", sAdjustAmt, i) Then GoTo BEFORE_EXIT
      Next i
   End If
   
   If Not ShowLookUpJournal Then
      GoTo BEFORE_EXIT
   End If
   If Not mClsJournal.AddVar_InsAcc(lngSin) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A1_InsAdjustBankBalance", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mAdjustId = val(SASDGetValue(gSaSc, lngSout, "ADJUST_ID"))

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
   Dim pData() As String
   Dim iRowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sAdjustType As String
   Dim sWhereType As String
   Dim sBudgetYear As String
   Dim sTotalAmt As String
   Dim sSendFlag As String
   Dim sSendDate As String
   Dim sSendGfNo As String
   Dim sReceiveFlag As String
   Dim sReceiveDate As String
   Dim sReceiveGfNo As String
   Dim sReceiveName As String
   Dim sReceivePos As String
   Dim sExpId As String
   Dim sExpDetailId As String
   Dim sAccountId As String
   Dim sAdjustAmt As String
   
   UpdateData = False
   
   sAdjustType = IIf(optRefDoc(0).value, "I", "D")
   If cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD Or cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD Then
      sWhereType = "E"
      sBudgetYear = cboBudgetYear.text
      sTotalAmt = UnFormat_Number(txtTotalAmt.text)
   Else
      sWhereType = "B"
      sTotalAmt = UnFormat_Number(txtAdjustAmt.text)
      sSendFlag = IIf(chkSendCenter.value, FLAG_Y, FLAG_N)
      sSendDate = DateDMY2YMD(mskDate(1).text)
      sSendGfNo = Trim$(txtSendGF.text)
      sReceiveFlag = IIf(chkReceive.value, FLAG_Y, FLAG_N)
      sReceiveDate = DateDMY2YMD(mskDate(2).text)
      sReceiveGfNo = Trim$(txtCenterRecGF.text)
      sReceiveName = cboCenterRecName.text
      sReceivePos = Trim$(txtCenterRecPos.text)
   End If
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ADJUST_ID", mAdjustId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BOOK_BANK_ID", mBookBankId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ADJUST_DATE", DateDMY2YMD(mskDate(0).text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "J9_NO", Trim$(txtJ9No.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ADJUST_TYPE", sAdjustType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "WHERE_TYPE", sWhereType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EXP_BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECORDER_NAME", cboRecName.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECORDER_POS", txtRecPos.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_ADJUST_AMT", sTotalAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SEND_FLAG", sSendFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SEND_DATE", sSendDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SEND_GF_NO", sSendGfNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_FLAG", sReceiveFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", sReceiveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_GF_NO", sReceiveGfNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", sReceiveName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", sReceivePos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD Or cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD Then
      If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", grdData.Rowcount) Then GoTo BEFORE_EXIT
      For i = 0 To grdData.Rowcount - 1
         sExpId = mCArray(i + 1, COL.C_EXP_ID)
         sExpDetailId = mCArray(i + 1, COL.C_EXP_D_ID)
         sAccountId = mCArray(i + 1, COL.C_ACC_ID)
         sAdjustAmt = UnFormat_Number(mCArray(i + 1, COL.C_ADJUST_AMT))
   
         If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_ID", sExpId, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_D_ID", sExpDetailId, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "ACC_ID", sAccountId, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "ADJUST_AMT", sAdjustAmt, i) Then GoTo BEFORE_EXIT
      Next i
   End If
   
   If Not ShowLookUpJournal Then
      GoTo BEFORE_EXIT
   End If
   If Not mClsJournal.AddVar_InsAcc(lngSin) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A1_UpdAdjustBankBalance", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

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
   Dim pData() As String
   Dim iRowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   
   DeleteData = False
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ADJUST_ID", mAdjustId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A1_DelAdjustBankBalance", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   DeleteData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
   On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim pData() As String
   Dim iRowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   
   GetData = False

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ADJUST_ID", mAdjustId) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A1_GetAdjustBankBalance", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mAdjustId = SASDGetValue(gSaSc, lngSout, "ADJUST_ID")
   mskOrg.text = Format_Org(SASDGetValue(gSaSc, lngSout, "ORG_FULLCODE"))
   If Not GetOrg_Acc(mCOrg, mskOrg, ALL_ORG, False) Then
      GoTo BEFORE_EXIT
   End If
   Call FillOrg
   mskDate(0).text = ThaiDate(SASDGetValue(gSaSc, lngSout, "ADJUST_DATE"))
   txtJ9No.text = SASDGetValue(gSaSc, lngSout, "J9_NO")
   
   If SASDGetValue(gSaSc, lngSout, "ADJUST_TYPE") = "I" Then
      optRefDoc(0).value = True
      Call OnClickAdjustType
      If SASDGetValue(gSaSc, lngSout, "WHERE_TYPE") = "E" Then
         cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD
         Call OnClickInsType
         cboBudgetYear.text = SASDGetValue(gSaSc, lngSout, "EXP_BUDGET_YEAR")
      Else
         cboInsType.text = CONST_COMBO_ADD_STORE
         Call OnClickInsType
      End If
      
   Else
      optRefDoc(1).value = True
      Call OnClickAdjustType
      If SASDGetValue(gSaSc, lngSout, "WHERE_TYPE") = "E" Then
         cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD
         Call OnClickInsType
         cboBudgetYear.text = SASDGetValue(gSaSc, lngSout, "EXP_BUDGET_YEAR")
      Else
         cboInsType.text = CONST_COMBO_DEL_STORE
         Call OnClickInsType
      End If
      
   End If
   
   cboRecName.text = SASDGetValue(gSaSc, lngSout, "RECORDER_NAME")
   txtRecPos.text = SASDGetValue(gSaSc, lngSout, "RECORDER_POS")
   
   If cboInsType.text = CONST_COMBO_ADD_EXPENSE_CARD Or cboInsType.text = CONST_COMBO_DEL_EXPENSE_CARD Then
      '' Detail 1
      iRowCount = SASDGetValue(gSaSc, lngSout, "REC_COUNT")
      Set cls = New clsPipeData
      Call cls.init(gSaSc, ColumnPipe, iRowCount, COL.C_COUNT, lngSout)
      Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
      Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
      Call cls.SetValue(COL.C_EXP_NAME, "EXP_NAME")
      Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
      Call cls.SetValue(COL.C_ADJUST_AMT, "ADJUST_AMT")
      Call cls.SetValue(COL.C_BALANCE_AMT, "BG_REMAIN_BF ")
      Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
      Call cls.SetValue(COL.C_EXP_ID, "EXP_ID")
      Call cls.SetValue(COL.C_EXP_D_ID, "EXP_D_ID")
      
      ReDim pData(COL.C_COUNT) As String
      For i = 0 To iRowCount - 1
         pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
         pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
         pData(COL.C_EXP_NAME) = cls.GetValue(COL.C_EXP_NAME)
         pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
         pData(COL.C_ADJUST_AMT) = Format_Number(cls.GetValue(COL.C_ADJUST_AMT))
         pData(COL.C_BALANCE_AMT) = Format_Number(cls.GetValue(COL.C_BALANCE_AMT))
         pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
         pData(COL.C_EXP_ID) = cls.GetValue(COL.C_EXP_ID)
         pData(COL.C_EXP_D_ID) = cls.GetValue(COL.C_EXP_D_ID)
         
         mCArray.Add pData
      Next i
      mCGridEX.Rebind
      Call calTotalAMT
      Call FillDetail
      
   ElseIf cboInsType.text = CONST_COMBO_ADD_STORE Or cboInsType.text = CONST_COMBO_DEL_STORE Then
      '' Detail 2
      txtAdjustAmt.text = Format_Number(SASDGetValue(gSaSc, lngSout, "ADJUST_AMT"))
      If SASDGetValue(gSaSc, lngSout, "SEND_FLAG") = FLAG_Y Then
         chkSendCenter.value = CHECKED
         Call OnClickSendCenter
         mskDate(1).text = ThaiDate(SASDGetValue(gSaSc, lngSout, "SEND_DATE"))
         txtSendGF.text = SASDGetValue(gSaSc, lngSout, "SEND_GF_NO")
         If SASDGetValue(gSaSc, lngSout, "RECEIVE_FLAG") = FLAG_Y Then
            chkReceive.value = CHECKED
            mskDate(2).text = ThaiDate(SASDGetValue(gSaSc, lngSout, "RECEIVE_DATE"))
            txtCenterRecGF.text = SASDGetValue(gSaSc, lngSout, "RECEIVE_GF_NO")
            cboCenterRecName.text = SASDGetValue(gSaSc, lngSout, "RECEIVE_NAME")
            txtCenterRecPos.text = SASDGetValue(gSaSc, lngSout, "RECEIVE_POS")
         End If
      End If
      
   End If
   
   txtCreateUser.text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   GetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function
