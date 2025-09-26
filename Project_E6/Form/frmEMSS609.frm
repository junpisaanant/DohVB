VERSION 5.00
Begin VB.Form frmEMSS609 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7515
   ClientLeft      =   195
   ClientTop       =   2010
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7515
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   20
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   120
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1560
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3000
      TabIndex        =   16
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8775
      TabIndex        =   18
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4455
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "ข้อมูลทะเบียนผู้จำหน่าย"
      Height          =   6675
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1695
         Left            =   810
         TabIndex        =   40
         Top             =   3600
         Width           =   10065
         Begin EMS.SmartTextBox txtAccRemark 
            Height          =   315
            Left            =   2400
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   1110
            Width           =   6795
            _ExtentX        =   11986
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   999999999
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
         Begin EMS.SmartTextBox txtAccNo 
            Height          =   315
            Left            =   2400
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   720
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   999999999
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
         Begin EMS.SmartTextBox txtGfmisCode 
            Height          =   315
            Left            =   2400
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   330
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   999999999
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
         Begin EMS.SmartTextBox txtTax 
            Height          =   315
            Left            =   6480
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   330
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   999999999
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
            Left            =   6480
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   720
            Width           =   2745
            _ExtentX        =   4842
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   999999999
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
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสผู้ขาย GFMIS"
            Height          =   195
            Index           =   18
            Left            =   1140
            TabIndex        =   45
            Top             =   390
            Width           =   1200
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อบัญชี"
            Height          =   195
            Index           =   17
            Left            =   5895
            TabIndex        =   44
            Top             =   750
            Width           =   540
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บัญชีธนาคาร"
            Height          =   195
            Index           =   16
            Left            =   1080
            TabIndex        =   43
            Top             =   750
            Width           =   1260
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ประจำตัวผู้เสียภาษีอากร"
            Height          =   195
            Index           =   15
            Left            =   4410
            TabIndex        =   42
            Top             =   390
            Width           =   2025
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ(การผูกหลักผู้ขาย)"
            Height          =   195
            Index           =   14
            Left            =   420
            TabIndex        =   41
            Top             =   1110
            Width           =   1920
         End
      End
      Begin VB.CheckBox chkMat 
         BackColor       =   &H00FFFFFF&
         Caption         =   "วัสดุสำนักงาน"
         CausesValidation=   0   'False
         Height          =   255
         Left            =   4560
         TabIndex        =   4
         Top             =   1410
         Width           =   1305
      End
      Begin VB.CheckBox chkAssEQ 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครุภัณฑ์เครื่องจักรกล"
         Height          =   255
         Left            =   6420
         TabIndex        =   5
         Top             =   1410
         Width           =   1785
      End
      Begin VB.CheckBox chkAssOff 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครุภัณฑ์สำนักงาน"
         Height          =   255
         Left            =   9000
         TabIndex        =   6
         Top             =   1410
         Width           =   1515
      End
      Begin VB.CheckBox chkPart 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อะไหล่"
         Height          =   255
         Left            =   3210
         TabIndex        =   3
         Top             =   1410
         Width           =   1155
      End
      Begin VB.ComboBox cboData 
         Height          =   315
         ItemData        =   "frmEMSS609.frx":0000
         Left            =   3210
         List            =   "frmEMSS609.frx":0002
         TabIndex        =   8
         Text            =   "cboData"
         Top             =   2085
         Width           =   1890
      End
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         Height          =   255
         Left            =   3210
         TabIndex        =   13
         Top             =   3270
         Width           =   1155
      End
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Left            =   3810
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   675
         Width           =   315
      End
      Begin EMS.SmartTextBox txtDateModify 
         Height          =   315
         Left            =   9650
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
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
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtUserModify 
         Height          =   315
         Left            =   6350
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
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
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtDateCreate 
         Height          =   315
         Left            =   3700
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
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
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtUserCreate 
         Height          =   315
         Left            =   650
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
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
         ForeColor       =   -2147483630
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
         Left            =   3210
         TabIndex        =   7
         Top             =   1710
         Width           =   7485
         _ExtentX        =   13203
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
      Begin EMS.SmartTextBox txtSupName 
         Height          =   315
         Left            =   3210
         TabIndex        =   2
         Top             =   1020
         Width           =   5520
         _ExtentX        =   9737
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
      Begin EMS.SmartTextBox txtSupCode 
         Height          =   315
         Left            =   3210
         TabIndex        =   0
         Top             =   675
         Width           =   555
         _ExtentX        =   979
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
      Begin EMS.SmartTextBox txtZipcode 
         Height          =   315
         Left            =   6120
         TabIndex        =   9
         Top             =   2085
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   99999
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
      Begin EMS.SmartTextBox txtTel 
         Height          =   315
         Left            =   3210
         TabIndex        =   10
         Top             =   2460
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   999999999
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
      Begin EMS.SmartTextBox txtFax 
         Height          =   315
         Left            =   6120
         TabIndex        =   11
         Top             =   2460
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   999999999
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   3210
         TabIndex        =   12
         Top             =   2850
         Width           =   7485
         _ExtentX        =   13203
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   9999999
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทสินค้า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   13
         Left            =   2220
         TabIndex        =   39
         Top             =   1410
         Width           =   945
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   8
         Left            =   2685
         TabIndex        =   38
         Top             =   3270
         Width           =   465
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้จำหน่าย/ ผู้รับจ้าง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1635
         TabIndex        =   37
         Top             =   1080
         Width           =   1530
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Index           =   7
         Left            =   2490
         TabIndex        =   36
         Top             =   2910
         Width           =   675
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เบอร์โทรสาร"
         Height          =   195
         Index           =   6
         Left            =   5190
         TabIndex        =   35
         Top             =   2520
         Width           =   885
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เบอร์โทรศัพท์"
         Height          =   195
         Index           =   5
         Left            =   2190
         TabIndex        =   34
         Top             =   2520
         Width           =   975
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสไปรษณีย์"
         Height          =   195
         Index           =   4
         Left            =   5145
         TabIndex        =   33
         Top             =   2130
         Width           =   930
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ที่อยู่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   2865
         TabIndex        =   32
         Top             =   1770
         Width           =   300
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสผู้จำหน่าย / ผู้รับจ้าง"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   0
         Left            =   1500
         TabIndex        =   31
         Top             =   735
         Width           =   1665
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จังหวัด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   2715
         TabIndex        =   30
         Top             =   2130
         Width           =   465
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Index           =   11
         Left            =   5595
         TabIndex        =   29
         Top             =   6360
         Width           =   675
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Index           =   12
         Left            =   8700
         TabIndex        =   28
         Top             =   6360
         Width           =   885
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Index           =   10
         Left            =   3000
         TabIndex        =   27
         Top             =   6360
         Width           =   645
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   26
         Top             =   6360
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   19
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS609"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS609"
Private Const FORM_TITLE = "ข้อมูลทะเบียนผู้จำหน่าย"
Private Const SCREEN_ID = "EMSS609"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode

Private lPrv_Id(100) As Long
Private lNumProvince As Long
Private sPrv_Name(100) As String

Private sOldSupID As String
Private sOldOrgId As String
Private sOldPairProvinceID As String
Private sOldPairProvinceName As String

Private on_first_load As Boolean

Private sPrvID As String
Private sSupCodeOld As String
Private strSupCodeOld As String

Private m_colClsSup As Collection
Private m_colClsSupOld As Collection
Private mOld_Doc_no As String


'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################

Public Property Let Mode(pData As Enum_ScrMode)
   iMode = pData
End Property




'Private Sub cboData_Click()
'On Error GoTo ErrHandle
'    If Trim$(cboData.Text) = Trim$(sOldPairProvinceName) Then
'       sPrvID = sOldPairProvinceID
'    ElseIf Check_Province_ID(sPrvID) Then
'       GoTo BEFORE_EXIT
'    Else
'       sPrvID = lPrv_Id(cboData.listindex + 1)
'    End If
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cboData_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub



'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   iModeOld = iMode
   iMode = Add
   Set m_colClsSupOld = m_colClsSup
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearField
   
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
   iModeOld = iMode
   Call MyCancelClick
   mLock.UnlockUI
   If Not txtSupCode.Enabled Then
      txtSupCode.Enabled = True
   End If
   txtSupCode.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyCancelClick()
On Error GoTo ErrHandle
   iMode = iModeOld
   
   If iMode = Add Then
      iMode = Initial
      Call ClearField
   Else
      
      Call LoadAll
      Call ClearFieldNonHeader
      If Not GetData Then
         iMode = Ready
         GoTo BEFORE_EXIT
      End If
      Call LoadAll
      iMode = Ready  'ต้องไว้หลัง LoadAll
   End If
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCancelClick")
   Err.Raise gErrhandler.LastErrNo, "MyCancelClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not MyDeleteClick Then
      mLock.UnlockUI
      If Not txtSupCode.Enabled Then
         txtSupCode.Enabled = True
      End If
      txtSupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   strSupCodeOld = ""
   Call ClearData
   Call ClearField
   iMode = Initial
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
   MyDeleteClick = False
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not DeleteData Then
         GoTo BEFORE_EXIT
      End If
   Else
      GoTo BEFORE_EXIT
   End If
   MyDeleteClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iModeOld = iMode
   iMode = Edit
   Set m_colClsSupOld = m_colClsSup
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mLock.UnlockUI
   txtSupCode.SetFocus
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
   Me.Hide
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not MySaveClick Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Not GetData Then
      Call ClearData
      Call ClearField
      iMode = Initial
      GoTo BEFORE_EXIT
   End If
   Call LoadAll
   iMode = Ready
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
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

Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle
   MySaveClick = False
   Set m_colClsSupOld = m_colClsSup
   Set m_colClsSup = Nothing
   Set m_colClsSup = New Collection
   If Not ValidateData Then GoTo BEFORE_EXIT
   Select Case iMode
      Case Add
         strSupCodeOld = ""
         sSupCodeOld = ""
         If Not AddData Then
            mLock.UnlockUI
            If Not txtSupCode.Enabled Then
               txtSupCode.Enabled = True
            End If
            txtSupCode.SetFocus
            Set m_colClsSup = m_colClsSupOld
            GoTo BEFORE_EXIT
         End If
      Case Edit
         If Not EditData Then
            mLock.UnlockUI
            If Not txtSupCode.Enabled Then
               txtSupCode.Enabled = True
            End If
            txtSupCode.SetFocus
            Set m_colClsSup = m_colClsSupOld
            GoTo BEFORE_EXIT
         End If
         iMode = Ready
   End Select
   Set m_colClsSupOld = m_colClsSup
   MySaveClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MySeachClick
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

Private Sub MySeachClick()
On Error GoTo ErrHandle
   
   iModeOld = iMode

   frmEMSS627.lSTATUS_ALL = "Y"
   frmEMSS627.ModeOld = iModeOld
   frmEMSS627.Show vbModal, Me
   If frmEMSS627.Choose Then
      'getdata[
      Set m_colClsSup = frmEMSS627.ColClsSup
      ']
      sSupCodeOld = txtSupCode.Text
      strSupCodeOld = txtSupCode.Text
      txtSupCode.Text = frmEMSS627.gSUPPLIER_CODE
      Call GetData
      Call LoadAll
      iMode = Ready
   Else
      iMode = iModeOld
   End If
   mLock.UnlockUI
   If Not txtSupCode.Enabled Then
      txtSupCode.Enabled = True
   End If
   txtSupCode.SetFocus
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS627)
   Set frmEMSS627 = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   Err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdView_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MySeachClick
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   
   If on_first_load Then
      mLock.UnlockUI
      txtSupCode.SetFocus
      on_first_load = False
   End If
   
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
   
   on_first_load = True
      
   mSCREEN_NO = SCREEN_ID '& "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdView.tag = "SEARCH"
      
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Set m_colClsSup = New Collection
   iMode = Initial
   KeyPreview = True
   Call InitForm_Style(Me, , True)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call LoadCombo
   Call LoadProvince
   cboData.listindex = -1
   cboData.Text = ""
   mOld_Doc_no = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set m_colClsSup = Nothing
   Set m_colClsSupOld = Nothing
   Set frmEMSS609 = Nothing
   frmMainMenu.Show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





Private Sub txtAddress_GotFocus()
On Error GoTo ErrHandle
   If txtAddress.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAddress)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtFax_GotFocus()
On Error GoTo ErrHandle
   If txtFax.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtFax)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFax_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   If txtRemark.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtRemark)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupCode_Change()
On Error GoTo ErrHandle
 If iMode <> Edit And iMode <> Add Then
   mOld_Doc_no = ""
   If sSupCodeOld <> "" Then
      If Trim$(sSupCodeOld) <> Trim$(txtSupCode.Text) Then
         Call ClearField_ExceptSup
         sSupCodeOld = ""
      End If
   End If
   If iMode = Ready Then
      iMode = Initial
      Call ClearFieldNonHeader
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
 End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupCode_GotFocus()
On Error GoTo ErrHandle
   If txtSupCode.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtSupCode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------------------------------------------------------------------
'                                           Textbox_Event
'------------------------------------------------------------------------------------------------
Private Sub txtSupCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim obj As control
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii = 13 And iMode <> Edit And iMode <> Add Then
      
      If Not CheckKeyPress_Permission(cmdView.tag, KeyAscii) Then
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtSupCode.Text) = "" Then
            iMode = Initial
            Call ClearField
            Call ClearData
            mLock.UnlockUI
            If txtSupCode.Enabled And txtSupCode.Visible Then
               txtSupCode.SetFocus
            End If
            GoTo BEFORE_EXIT
      Else
           If Trim$(mOld_Doc_no) <> Trim$(txtSupCode.Text) Then
                If Not GetData() Then
                   iMode = Initial
                   Call ClearField_ExceptSup
                   Call ClearData
                   mLock.UnlockUI
                   If txtSupCode.Enabled And txtSupCode.Visible Then
                      txtSupCode.SetFocus
                   End If
                   strSupCodeOld = ""
                   mOld_Doc_no = ""
                   GoTo BEFORE_EXIT
                Else
                   sSupCodeOld = txtSupCode.Text
                   strSupCodeOld = txtSupCode.Text
                   mOld_Doc_no = Trim$(txtSupCode.Text)
                   Call LoadAll
                   iMode = Ready
                End If
          End If
      End If
   End If
   
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearData()
On Error GoTo ErrHandle
   Set m_colClsSup = Nothing
   Set m_colClsSupOld = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearFieldNonHeader()
On Error GoTo ErrHandle
Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.Name <> txtSupCode.Name Then
         obj.Text = ""
      End If
      If (TypeOf obj Is ComboBox) Then
         obj.Text = ""
         obj.listindex = -1
      End If
      If (TypeOf obj Is CheckBox) Then
         obj.value = "0"
      End If
   Next obj
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldNonHeader", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
   Call ClearFieldNonHeader
   txtSupCode.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub LoadAll()
On Error GoTo ErrHandle
Dim lngindex As Long
Dim lProvinceId As Long
Dim i As Long

   If m_colClsSup Is Nothing Then
      GoTo BEFORE_EXIT
   Else
      If Not m_colClsSup.count > 0 Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   sOldOrgId = m_colClsSup.Item(1).OrgID
   sOldSupID = m_colClsSup.Item(1).SupID
   txtSupCode.Text = m_colClsSup.Item(1).SupCode
   txtSupName.Text = m_colClsSup.Item(1).SupName
   txtAddress.Text = m_colClsSup.Item(1).Address
   
   lProvinceId = CLng(m_colClsSup.Item(1).ProvinceID) - 1
   
   For i = 0 To lNumProvince - 1
      If lPrv_Id(i) = lProvinceId Then
         lngindex = i
      End If
   Next i
   
   If lngindex < -1 Then
      lngindex = -1
   End If
   cboData.listindex = lngindex
   If cboData.Text <> m_colClsSup.Item(1).ProvinceName Then
      cboData.listindex = -1
      cboData.Text = m_colClsSup.Item(1).ProvinceName
   End If
      
   sOldPairProvinceID = m_colClsSup.Item(1).ProvinceID
   sOldPairProvinceName = m_colClsSup.Item(1).ProvinceName
      
   txtZipcode.Text = m_colClsSup.Item(1).PostCode
   txtTel.Text = m_colClsSup.Item(1).Phone
   txtFax.Text = m_colClsSup.Item(1).Fax
   txtRemark.Text = m_colClsSup.Item(1).REMARK
   If m_colClsSup.Item(1).Status = "Y" Then
      chkStatus.value = 1
   ElseIf m_colClsSup.Item(1).Status = "N" Then
      chkStatus.value = 0
   End If

   txtUserCreate.Text = m_colClsSup.Item(1).CrUser
   txtDateCreate.Text = m_colClsSup.Item(1).CrDate
   txtUserModify.Text = m_colClsSup.Item(1).UUser
   txtDateModify.Text = m_colClsSup.Item(1).UDate
   
   
   
   Call ChkByVal(chkPart, m_colClsSup.Item(1).partFlag)
   Call ChkByVal(chkMat, m_colClsSup.Item(1).offMatFLag)
   Call ChkByVal(chkAssEQ, m_colClsSup.Item(1).assOffEGFlag)
   Call ChkByVal(chkAssOff, m_colClsSup.Item(1).assOffFlag)
   
   txtGfmisCode.Text = m_colClsSup.Item(1).gfmisCode
   txtTax.Text = Format_TaxId(m_colClsSup.Item(1).taxId)
   txtAccNo.Text = Format_BookBankNo(m_colClsSup.Item(1).bookNo)
   txtAccName.Text = m_colClsSup.Item(1).bookName
   txtAccRemark.Text = m_colClsSup.Item(1).accRemark
'   m_colClsSup.Item(1).accUUser
'   m_colClsSup.Item(1).accUDTM
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadAll")
   Err.Raise gErrhandler.LastErrNo, "LoadAll", gErrhandler.LastErrMsg
End Sub
Private Function GetValueByChk(ByVal chk As CheckBox) As String
On Error GoTo ErrHandle
   If chk.value = "1" Or chk.value = "-1" Then
      GetValueByChk = "Y"
   Else
      GetValueByChk = "N"
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetValueByChk")
   Err.Raise gErrhandler.LastErrNo, "GetValueByChk", gErrhandler.LastErrMsg
End Function
Private Sub ChkByVal(ByVal chk As CheckBox, value As String)
On Error GoTo ErrHandle

   If value <> "Y" Then GoTo BEFORE_EXIT
   
   chk.value = "1"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkByVal")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub LoadCombo()
On Error GoTo ErrHandle
   
   'Call ShowProvince
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItem")
   Err.Raise gErrhandler.LastErrNo, "AddItem", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'CommandButton
         cmdView.Enabled = cBoolTag(cmdView.tag)
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
            End If
         Next obj
         txtSupCode.Locked = False
         'Checkbox
         chkStatus.Enabled = False
         'Combobox
         cboData.Enabled = False
      Case Add
         cmdView.Enabled = False
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = True
            End If
         Next obj
         If Not txtSupCode.Locked And txtSupCode.Visible And txtSupCode.Text = "" Then
            mLock.UnlockUI
            txtSupCode.SetFocus
         End If
         'Checkbox
         chkStatus.Enabled = True
         chkStatus.value = 1
         'Combobox
         cboData.Enabled = True
            
      Case Edit
         cmdView.Enabled = False
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = True
            End If
         Next obj
         'Checkbox
         chkStatus.Enabled = True
         'Combobox
         cboData.Enabled = True
      Case Ready
         cmdView.Enabled = cBoolTag(cmdView.tag)
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
            End If
         Next obj
         txtSupCode.Locked = False
         'Checkbox
         If chkStatus.Enabled Then
            chkStatus.Enabled = False
         End If
         'Combobox
         cboData.Enabled = False
   End Select
   txtGfmisCode.Locked = True
   txtTax.Locked = True
   txtAccNo.Locked = True
   txtAccName.Locked = True
   txtAccRemark.Locked = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim o_Supplier As clsSupplier
Dim strPrvId As String
   Set o_Supplier = New clsSupplier
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   If Trim$(txtSupCode.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtSupCode.Text) <> "" And Len(Trim$(txtSupCode.Text)) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblData(0).Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtSupName.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(1).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSupName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtAddress.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(2).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAddress.SetFocus
      GoTo BEFORE_EXIT
   End If
   If (cboData.listindex = -1 And Trim$(cboData.Text) = "") Then
      Call MsgBox(GetMsg(Missing_Data, lblData(3).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboData.SetFocus
      GoTo BEFORE_EXIT
   ElseIf (Trim$(cboData.Text) <> "") Then
      If Trim$(cboData.Text) <> Trim$(sOldPairProvinceName) Then
         If Not Check_Province_ID(strPrvId) Then
            Call MsgBox(GetMsg(Missing_Data, lblData(3).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboData.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   If Len(txtSupCode.Text) < 2 Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtZipcode.Text) <> "" And Len(txtZipcode.Text) < 5 Then
      Call MsgBox("ข้อมูลรหัสไปรษณีย์ไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtZipcode.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Trim$(txtZipcode.Text) <> "" And Len(txtZipcode.Text) = 5 Then
      If Not IsNumeric(txtZipcode.Text) Then
         Call MsgBox("ข้อมูลรหัสไปรษณีย์ไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtZipcode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
      

   If GetValueByChk(chkAssEQ) = "N" And GetValueByChk(chkAssOff) = "N" And _
      GetValueByChk(chkPart) = "N" And GetValueByChk(chkMat) = "N" Then
      
      Call MsgBox(GetMsg(Missing_Data, "ประเภทสินค้า อย่างน้อย 1 รายการ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      chkPart.SetFocus
      GoTo BEFORE_EXIT
   End If
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   If iMode = Edit Then
      If sOldSupID <> "" Then
         o_Supplier.SupID = sOldSupID
      Else
         o_Supplier.SupID = m_colClsSupOld.Item(1).SupID
      End If
      If sOldOrgId <> "" Then
         o_Supplier.OrgID = sOldOrgId
      Else
         o_Supplier.OrgID = m_colClsSupOld.Item(1).OrgID
      End If
   End If
   o_Supplier.SupCode = Trim$(txtSupCode.Text)
   o_Supplier.SupName = Trim$(txtSupName.Text)
   o_Supplier.Address = Trim$(txtAddress.Text)
   o_Supplier.ProvinceID = cboData.listindex
   o_Supplier.PostCode = Trim$(txtZipcode.Text)
   o_Supplier.Phone = Trim$(txtTel.Text)
   o_Supplier.Fax = Trim$(txtFax.Text)
   o_Supplier.REMARK = Trim$(txtRemark.Text)
   If chkStatus.value = 0 Then
      o_Supplier.Status = "N"
   Else
      o_Supplier.Status = "Y"
   End If
   m_colClsSup.Add o_Supplier
   
   
   
'------------------------------------------------------------------------------------------------
   ValidateData = True
BEFORE_EXIT:
   Set o_Supplier = Nothing
   Exit Function
ErrHandle:
   Set o_Supplier = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function AddVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sOrg As String, sCode As String, sName As String, sAddress As String
Dim sPost As String, sPhone As String, sFax As String
Dim sMark As String, sStatus As String
Dim sData As String, sID As String
AddVar = False
   sOrg = gUser.Org_ID
   sCode = Trim$(txtSupCode.Text)
   sName = Trim$(txtSupName.Text)
   sAddress = Trim$(txtAddress.Text)
   sID = m_colClsSup.Item(1).SupID
   
   If cboData.listindex = -1 And cboData.Text <> "" Then
      If Not Check_Province_ID(sPrvID) Then
         Call MsgBox(GetMsg(Missing_Data, lblData(3).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         cboData.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      sPrvID = lPrv_Id(cboData.listindex + 1)
   End If
   
   sPost = m_colClsSup.Item(1).PostCode
   sPhone = m_colClsSup.Item(1).Phone
   sFax = m_colClsSup.Item(1).Fax
   sMark = m_colClsSup.Item(1).REMARK
   sStatus = m_colClsSup.Item(1).Status
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_ID", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ADDRESS", sAddress) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PRV_ID", sPrvID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "POST_CODE", sPost) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PHONE", sPhone) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FAX", sFax) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "PART_FLAG", GetValueByChk(chkPart)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "OFF_MAT_FLAG", GetValueByChk(chkMat)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ASS_EQ_FLAG", GetValueByChk(chkAssEQ)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ASS_OFF_FLAG", GetValueByChk(chkAssOff)) Then GoTo BEFORE_EXIT







AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long

   AddData = False

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_InsSupplier", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_UpdSupplier", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   txtUserModify.Text = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER")
   txtDateModify.Text = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
   
   EditData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sID As String
Dim sData As String
   DeleteData = False
   sID = m_colClsSup.Item(1).SupID
   pSASD = gSASc.SASDAlloc
'
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_ID", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not CallService(gSASc, "E6_DelSupplier", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_DelSupplier", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim sCode As String
Dim o_Supplier As clsSupplier

GetData = False

   pSASD = gSASc.SASDAlloc
'
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtSupCode.Text)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_GetSupplier", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   Set o_Supplier = New clsSupplier
   Set m_colClsSup = Nothing
   Set m_colClsSup = New Collection
   o_Supplier.SupID = gSASc.SASDGetValue(lngOutCode, "SUPPLIER_ID[0]")
   o_Supplier.OrgID = gSASc.SASDGetValue(lngOutCode, "ORG_ID[0]")
   o_Supplier.SupCode = gSASc.SASDGetValue(lngOutCode, "SUPPLIER_CODE[0]")
   o_Supplier.SupName = gSASc.SASDGetValue(lngOutCode, "SUPPLIER_NAME[0]")
   o_Supplier.Address = gSASc.SASDGetValue(lngOutCode, "ADDRESS[0]")
   o_Supplier.ProvinceID = gSASc.SASDGetValue(lngOutCode, "PRV_ID[0]")
   o_Supplier.ProvinceName = gSASc.SASDGetValue(lngOutCode, "PRV_NAME[0]")
   o_Supplier.PostCode = gSASc.SASDGetValue(lngOutCode, "POST_CODE[0]")
   o_Supplier.Phone = gSASc.SASDGetValue(lngOutCode, "PHONE[0]")
   o_Supplier.Fax = gSASc.SASDGetValue(lngOutCode, "FAX[0]")
   o_Supplier.REMARK = gSASc.SASDGetValue(lngOutCode, "REMARK[0]")
   o_Supplier.Status = gSASc.SASDGetValue(lngOutCode, "STATUS[0]")
   o_Supplier.CrUser = gSASc.SASDGetValue(lngOutCode, "CREATE_USER[0]")
   o_Supplier.CrDate = BCDate(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME[0]"))
   o_Supplier.UUser = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER[0]")
   o_Supplier.UDate = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME[0]"))

   o_Supplier.partFlag = gSASc.SASDGetValue(lngOutCode, "PART_FLAG[0]")
   o_Supplier.offMatFLag = gSASc.SASDGetValue(lngOutCode, "OFF_MAT_FLAG[0]")
   o_Supplier.assOffEGFlag = gSASc.SASDGetValue(lngOutCode, "ASS_EQ_FLAG[0]")
   o_Supplier.assOffFlag = gSASc.SASDGetValue(lngOutCode, "ASS_OFF_FLAG[0]")
   o_Supplier.gfmisCode = gSASc.SASDGetValue(lngOutCode, "GFMIS_CODE[0]")
   o_Supplier.taxId = gSASc.SASDGetValue(lngOutCode, "TAX_ID[0]")
   o_Supplier.bookNo = gSASc.SASDGetValue(lngOutCode, "BOOK_NO[0]")
   o_Supplier.bookName = gSASc.SASDGetValue(lngOutCode, "BOOK_NAME[0]")
   o_Supplier.accRemark = gSASc.SASDGetValue(lngOutCode, "ACC_REMARK[0]")
   o_Supplier.accUUser = gSASc.SASDGetValue(lngOutCode, "ACC_UPDATE_USER[0]")
   o_Supplier.accUDTM = gSASc.SASDGetValue(lngOutCode, "ACC_UPDATE_DATETIME[0]")


   Call m_colClsSup.Add(o_Supplier)

   GetData = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Set o_Supplier = Nothing
   Exit Function
ErrHandle:
   Set o_Supplier = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub LoadProvince()
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
   
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbExclamation, "Error")
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORDER_BY", "N") Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstProvince", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call MsgBox("SASD Call Service Error : " & gSASc.GetLastError)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_LstProvince", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      GoTo BEFORE_EXIT
   End If
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   lNumProvince = Rowcount

   For i = 0 To Rowcount - 1
      cboData.AddItem (gSASc.SASDGetValue(rcode, "PRV_NAME" & "[" & i & "]"))
      sPrv_Name(i + 1) = (gSASc.SASDGetValue(rcode, "PRV_NAME" & "[" & i & "]"))
      lPrv_Id(i + 1) = (gSASc.SASDGetValue(rcode, "PRV_ID" & "[" & i & "]"))
   Next i
  
   If Not gSASc.SASDFree(pSASD) Then
      MsgBox "SASD Free Error : " & gSASc.GetLastError
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadProvince")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'Private Sub cboData_Click()
'On Error GoTo ErrHandle
'   MsgBox "listindex = " & CStr(cboData.listindex)
'   MsgBox "จังหวัด = " & CStr(lPrv_Id(cboData.listindex))
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cboData_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtSupName_GotFocus()
On Error GoTo ErrHandle
   If txtSupName.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtSupName)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtTel_GotFocus()
On Error GoTo ErrHandle
   If txtTel.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtTel)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTel_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtZipcode_GotFocus()
On Error GoTo ErrHandle
   If txtZipcode.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtZipcode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtZipcode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Check_Province_ID(ByRef sProvinceID As String) As Boolean
On Error GoTo ErrHandle
Dim i As Long
      
Check_Province_ID = False
      
      i = 0
      
      Do While i <= lNumProvince
         i = i + 1
         If (Trim$(sPrv_Name(i)) = Trim$(cboData.Text)) Then
             sProvinceID = CStr(lPrv_Id(i))
             Check_Province_ID = True
         End If
      Loop
      
'Check_Province_ID = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Province_ID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub ClearField_ExceptSup()
On Error GoTo ErrHandle
   Call ClearFieldNonHeader
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_ExceptSup")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
