VERSION 5.00
Begin VB.Form frmEMSS705 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7635
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7635
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   3000
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   4440
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8775
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   1560
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5895
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2710
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   595
         Width           =   315
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1275
         Left            =   120
         TabIndex        =   40
         Top             =   3840
         Width           =   11415
         Begin VB.CheckBox chkSTATUS 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   315
            Left            =   1980
            TabIndex        =   6
            Top             =   900
            Width           =   1155
         End
         Begin EMS.SmartTextBox txtUPPER_LIMIT 
            Height          =   315
            Left            =   2040
            TabIndex        =   5
            Top             =   480
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   7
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
         Begin EMS.SmartTextBox txtLOWER_LIMIT 
            Height          =   315
            Left            =   2040
            TabIndex        =   4
            Top             =   120
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   7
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
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   780
            TabIndex        =   43
            Top             =   915
            Width           =   1095
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดคงเหลือขั้นสูง"
            Height          =   255
            Left            =   780
            TabIndex        =   42
            Top             =   480
            Width           =   1215
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดคงเหลือขั้นต่ำ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   660
            TabIndex        =   41
            Top             =   120
            Width           =   1335
         End
      End
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   4200
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   960
         Width           =   315
      End
      Begin EMS.SmartTextBox txtUPDATE_DATETIME 
         Height          =   315
         Left            =   9630
         TabIndex        =   16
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
      Begin EMS.SmartTextBox txtUPDATE_USER 
         Height          =   315
         Left            =   6390
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2205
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
      Begin EMS.SmartTextBox txtCREATE_DATETIME 
         Height          =   315
         Left            =   3705
         TabIndex        =   18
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
      Begin EMS.SmartTextBox txtCREATE_USER 
         Height          =   315
         Left            =   690
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2205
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
      Begin EMS.SmartTextBox txtPART_SIZE 
         Height          =   315
         Left            =   2160
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   2400
         Width           =   5910
         _ExtentX        =   10425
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
      Begin EMS.SmartTextBox txtWARE_HOUSE 
         Height          =   315
         Left            =   2160
         TabIndex        =   2
         Top             =   3120
         Width           =   5895
         _ExtentX        =   10398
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
      Begin EMS.SmartTextBox txtPART_NAME 
         Height          =   315
         Left            =   2160
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   1320
         Width           =   5895
         _ExtentX        =   10398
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
      Begin EMS.SmartTextBox txtPART_CODE 
         Height          =   315
         Left            =   2160
         TabIndex        =   1
         Top             =   960
         Width           =   1995
         _ExtentX        =   3519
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
      Begin EMS.SmartTextBox txtREMARK 
         Height          =   315
         Left            =   2160
         TabIndex        =   3
         Top             =   3480
         Width           =   5895
         _ExtentX        =   10398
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
      Begin EMS.SmartTextBox txtPART_TYPE_CODE 
         Height          =   315
         Left            =   2160
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   1680
         Width           =   510
         _ExtentX        =   900
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtPART_TYPE_NAME 
         Height          =   315
         Left            =   2715
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1680
         Width           =   5340
         _ExtentX        =   9419
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtUNIT_CODE 
         Height          =   315
         Left            =   2160
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   2040
         Width           =   510
         _ExtentX        =   900
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtUNIT_SHORT_NAME 
         Height          =   315
         Left            =   2715
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   2040
         Width           =   5340
         _ExtentX        =   9419
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtPART_MODEL 
         Height          =   315
         Left            =   2160
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   2760
         Width           =   5895
         _ExtentX        =   10398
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
      Begin EMS.SmartTextBox txtMAKE_CODE 
         Height          =   315
         Left            =   2160
         TabIndex        =   0
         Top             =   595
         Width           =   510
         _ExtentX        =   900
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
      Begin EMS.SmartTextBox txtMAKE_NAME 
         Height          =   315
         Left            =   3090
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   600
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   -180
         TabIndex        =   45
         Top             =   640
         Width           =   2295
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่น"
         Height          =   255
         Left            =   1740
         TabIndex        =   39
         Top             =   2820
         Width           =   375
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   -180
         TabIndex        =   37
         Top             =   1365
         Width           =   2295
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยนับ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1140
         TabIndex        =   34
         Top             =   2085
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1140
         TabIndex        =   31
         Top             =   1725
         Width           =   975
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   -180
         TabIndex        =   30
         Top             =   1005
         Width           =   2295
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ที่เก็บ"
         Height          =   255
         Left            =   1740
         TabIndex        =   29
         Top             =   3165
         Width           =   375
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ขนาดพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1380
         TabIndex        =   28
         Top             =   2445
         Width           =   735
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   255
         Left            =   1380
         TabIndex        =   27
         Top             =   3480
         Width           =   735
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   23
         Top             =   6345
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8685
         TabIndex        =   22
         Top             =   6345
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   3030
         TabIndex        =   21
         Top             =   6345
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   210
         TabIndex        =   20
         Top             =   6345
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS705"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS705"
Private Const FORM_TITLE = "กำหนดยอดคงเหลือขั้นต่ำ"
Private Const SCREEN_ID = "EMSS705"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode

Private lost_focus_makecode As String
Private lost_focus_partcode As String
Private lost_focus_makename As String

Private mOld_make_no As String
Private mOld_part_no As String

Private Type TypeInput_Stack
   
   MAKE_ID As String
   PART_ID As String
   UNIT_ID As String
   INV_ID As String
   
   make_code As String
   MAKE_NAME As String
   PART_CODE As String
   PART_NAME As String
   PART_TYPE_CODE As String
   PART_TYPE_NAME As String
   UNIT_CODE As String
   UNIT_SHORT_NAME As String
   PART_SIZE As String
   PART_MODEL As String
   WARE_HOUSE As String
   Remark As String
   LOWER_LIMIT As String
   UPPER_LIMIT As String
   chkSTATUS As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
        
End Type
Private m705 As TypeInput_Stack
Private Oldm705 As TypeInput_Stack

Private OldtxtWARE_HOUSE As String
Private OldtxtREMARK As String
Private OldtxtLOWER_LIMIT As String
Private OldtxtUPPER_LIMIT As String
Private OldchkSTATUS As Long


Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Hide
   Unload Me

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



Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Search_721
   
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
Private Sub Search_721()
On Error GoTo ErrHandle

   Screen.MousePointer = vbHourglass
   frmEMSS721.lMAKE_CODE = Trim$(txtMAKE_CODE.Text)
   frmEMSS721.show vbModal, Me
   
   If frmEMSS721.Choose Then
      'Call ClearMake
      
      m705.make_code = frmEMSS721.gMAKE_CODE
      m705.MAKE_NAME = frmEMSS721.gMAKE_NAME
      m705.MAKE_ID = frmEMSS721.gMAKE_ID
      m705.PART_CODE = frmEMSS721.gPART_CODE
      m705.PART_NAME = frmEMSS721.gPART_NAME
      m705.PART_ID = frmEMSS721.gPART_ID
      m705.INV_ID = frmEMSS721.gINV_ID
      m705.PART_TYPE_CODE = frmEMSS721.gPART_TYPE_CODE
      m705.PART_TYPE_NAME = frmEMSS721.gPART_TYPE_NAME
      m705.UNIT_ID = frmEMSS721.gUNIT_ID
      m705.UNIT_CODE = frmEMSS721.gUNIT_CODE
      m705.UNIT_SHORT_NAME = frmEMSS721.gUNIT_SHORT_NAME
      m705.PART_SIZE = frmEMSS721.gPART_SIZE
      m705.PART_MODEL = frmEMSS721.gPART_MODEL
      m705.WARE_HOUSE = frmEMSS721.gWAREHOUSE
      m705.Remark = frmEMSS721.gREMARK
      m705.LOWER_LIMIT = frmEMSS721.gLOWER_LIMIT
      m705.UPPER_LIMIT = frmEMSS721.gUPPER_LIMIT
      m705.chkSTATUS = frmEMSS721.gStatus
      m705.CREATE_USER = frmEMSS721.gCREATE_USER
      m705.CREATE_DATETIME = frmEMSS721.gCREATE_DATETIME
      m705.UPDATE_USER = frmEMSS721.gUPDATE_USER
      m705.UPDATE_DATETIME = frmEMSS721.gUPDATE_DATETIME
      
      Call LoadAll
      
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If


BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS721)
   Set frmEMSS721 = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Search_721")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Search_722()
On Error GoTo ErrHandle

   Screen.MousePointer = vbHourglass
   frmEMSS722.SCREENNO = SCREEN_ID
   frmEMSS722.show vbModal
   
   'getdata[
   If frmEMSS722.Choose Then
      txtMAKE_CODE.Text = frmEMSS722.MakeCode
      txtMAKE_NAME.Text = frmEMSS722.MakeName
      m705.MAKE_ID = frmEMSS722.MakeID
      
      mLock.UnlockUI
      If txtPART_CODE.Enabled And txtPART_CODE.Visible Then
         txtPART_CODE.SetFocus
      End If
   End If
  ']
   

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS722)
   Set frmEMSS722 = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Search_722")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdView_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case index
      Case 0
         Call Search_721
      Case 1
         Call Search_722
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS705 = Nothing
   Screen.MousePointer = vbDefault
   frmMainMenu.show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   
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
   Call mLock.Init(Me)
   
   lost_focus_makecode = ""
   lost_focus_partcode = ""
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdEdit.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdView(0).tag = "SEARCH"
   cmdView(1).tag = "SEARCH"
      
   iMode = Initial
   Call InitForm_Style(Me, , True)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   mOld_make_no = ""
   mOld_part_no = ""
 

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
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
   
   Call GETOLD

   iModeOld = iMode
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)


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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   Call SAVEOLD
   
   iModeOld = iMode
   iMode = Edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
     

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
      
   If Not EditData Then
      GoTo BEFORE_EXIT
   Else
         'Call ClearField
         'iMode = Initial
         Call SAVEOLD
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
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
Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long

Dim sINV_ID As String
Dim sWARE_HOUSE As String
Dim sLOWER_LIMIT As String
Dim sUPPER_LIMIT As String
Dim sREMARK As String
Dim sStatus As String
Dim sUSER_NAME As String

Dim sData As String

   EditData = False
   
   sINV_ID = m705.INV_ID
   sWARE_HOUSE = Trim$(txtWARE_HOUSE.Text)
   sLOWER_LIMIT = Format_Number(Trim$(txtLOWER_LIMIT.Text), 0, False)
   sUPPER_LIMIT = Format_Number(Trim$(txtUPPER_LIMIT.Text), 0, False)
   sREMARK = Trim$(txtREMARK.Text)
   
   If chkSTATUS.value = 1 Then
      sStatus = "Y"
   Else
      sStatus = "N"
   End If
   
   sUSER_NAME = gUser.UserName
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INV_ID", sINV_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "WAREHOUSE", sWARE_HOUSE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "LOWER_LIMIT", sLOWER_LIMIT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "UPPER_LIMIT", sUPPER_LIMIT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E7_UpdInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Update(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   txtUPDATE_USER.Text = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER")
   txtUPDATE_DATETIME.Text = ThaiDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
      
   
   EditData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function



Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
    Select Case p_iActMode
        Case Initial

            cmdView(0).Enabled = cBoolTag(cmdView(0).tag)
            cmdView(0).Visible = True
            cmdView(1).Enabled = cBoolTag(cmdView(1).tag)
            
            cmdSave.Enabled = True
            cmdSave.Visible = False
            
            cmdCancel.Enabled = True
            cmdCancel.Visible = False
                                    
            cmdExit.Enabled = True
            cmdExit.Visible = True
            
            cmdEdit.Enabled = False
            cmdEdit.Visible = True
            cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
            cmdSearch.Visible = True
            
            cmdAdd.Enabled = False
            cmdAdd.Visible = False
            cmdDelete.Enabled = False
            cmdDelete.Visible = False
            cmdPrint.Enabled = False
            cmdPrint.Visible = False
            
            txtWARE_HOUSE.Locked = True
            txtREMARK.Locked = True
            txtLOWER_LIMIT.Locked = True
            txtUPPER_LIMIT.Locked = True
            chkSTATUS.Enabled = False
            
            txtPART_CODE.Locked = False
            txtMAKE_CODE.Locked = False
            
        Case Edit

            cmdView(0).Enabled = False
            cmdView(1).Enabled = False
                        
            cmdSave.Enabled = True
            cmdSave.Visible = True
            
            cmdCancel.Enabled = True
            cmdCancel.Visible = True
                                    
            cmdExit.Enabled = False
            cmdExit.Visible = False
            
            cmdEdit.Enabled = False
            cmdEdit.Visible = True
            cmdSearch.Enabled = False
            cmdSearch.Visible = False
            
            cmdAdd.Enabled = False
            cmdAdd.Visible = False
            cmdDelete.Enabled = False
            cmdDelete.Visible = False
            cmdPrint.Enabled = False
            cmdPrint.Visible = False
            
            txtWARE_HOUSE.Locked = False
            txtREMARK.Locked = False
            txtLOWER_LIMIT.Locked = False
            txtUPPER_LIMIT.Locked = False
            chkSTATUS.Enabled = True
            
            txtPART_CODE.Locked = True
            txtMAKE_CODE.Locked = True
        
        Case Ready
        
            cmdView(0).Enabled = cBoolTag(cmdView(0).tag)
            cmdView(0).Visible = True
            cmdView(1).Enabled = cBoolTag(cmdView(1).tag)
            
            cmdSave.Enabled = True
            cmdSave.Visible = False
            
            cmdCancel.Enabled = True
            cmdCancel.Visible = False
                                    
            cmdExit.Enabled = True
            cmdExit.Visible = True
            
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdEdit.Visible = True
            cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
            cmdSearch.Visible = True
            
            cmdAdd.Enabled = False
            cmdAdd.Visible = False
            cmdDelete.Enabled = False
            cmdDelete.Visible = False
            cmdPrint.Enabled = False
            cmdPrint.Visible = False
        
            txtWARE_HOUSE.Locked = True
            txtREMARK.Locked = True
            txtLOWER_LIMIT.Locked = True
            txtUPPER_LIMIT.Locked = True
            chkSTATUS.Enabled = False
            
            txtPART_CODE.Locked = False
            txtMAKE_CODE.Locked = False
            
        Case Else

   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   Call CLEAROLD

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub LoadAll()
On Error GoTo ErrHandle
   Dim sMakeId As String
   Dim sPartId As String
 
   sMakeId = m705.MAKE_ID
   sPartId = m705.PART_ID
   txtMAKE_CODE.Text = m705.make_code
   txtMAKE_NAME.Text = m705.MAKE_NAME
   If m705.make_code <> "" Then
      m705.MAKE_ID = sMakeId
   End If
   
   txtPART_CODE.Text = m705.PART_CODE
   txtPART_NAME.Text = m705.PART_NAME
   If m705.PART_CODE <> "" Then
      m705.PART_ID = sPartId
   End If
   txtPART_TYPE_CODE.Text = m705.PART_TYPE_CODE
   
   txtPART_TYPE_NAME.Text = m705.PART_TYPE_NAME
   txtUNIT_CODE.Text = m705.UNIT_CODE
   txtUNIT_SHORT_NAME.Text = m705.UNIT_SHORT_NAME
   txtPART_SIZE.Text = m705.PART_SIZE
   txtPART_MODEL.Text = m705.PART_MODEL
   
   txtWARE_HOUSE.Text = m705.WARE_HOUSE
   txtREMARK.Text = m705.Remark
   If m705.LOWER_LIMIT <> "" Then
      txtLOWER_LIMIT.Text = Format_Number(m705.LOWER_LIMIT, 0, True)
   Else
      txtLOWER_LIMIT.Text = ""
   End If
   If m705.UPPER_LIMIT <> "" Then
      txtUPPER_LIMIT.Text = Format_Number(m705.UPPER_LIMIT, 0, True)
   Else
      txtUPPER_LIMIT.Text = ""
   End If
   
   If m705.chkSTATUS = "Y" Then
      chkSTATUS.value = 1
   Else
      chkSTATUS.value = 0
   End If
   
   txtCREATE_USER.Text = m705.CREATE_USER
   txtCREATE_DATETIME.Text = BCDate(m705.CREATE_DATETIME)
   txtUPDATE_USER.Text = m705.UPDATE_USER
   txtUPDATE_DATETIME.Text = BCDate(m705.UPDATE_DATETIME)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadAll")
   Err.Raise gErrhandler.LastErrNo, "LoadAll", gErrhandler.LastErrMsg
End Sub

Private Sub ClearMake()
On Error GoTo ErrHandle

   txtMAKE_NAME.Text = ""
   txtMAKE_CODE.Text = ""
   m705.MAKE_ID = ""
   txtPART_CODE.Text = ""
   txtPART_NAME.Text = ""
   txtPART_TYPE_CODE.Text = ""
   txtPART_TYPE_NAME.Text = ""
   txtUNIT_CODE.Text = ""
   txtUNIT_SHORT_NAME.Text = ""
   txtPART_SIZE.Text = ""
   txtPART_MODEL.Text = ""
   txtWARE_HOUSE.Text = ""
   txtREMARK.Text = ""
   txtLOWER_LIMIT.Text = ""
   txtUPPER_LIMIT.Text = ""
   chkSTATUS.value = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMake")
   Err.Raise gErrhandler.LastErrNo, "ClearMake", gErrhandler.LastErrMsg
End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
   
   If Trim$(txtMAKE_CODE.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label7.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMAKE_CODE.Enabled And txtMAKE_CODE.Visible Then
         txtMAKE_CODE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPART_CODE.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label13.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPART_CODE.Enabled And txtPART_CODE.Visible Then
         txtPART_CODE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtLOWER_LIMIT.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label11.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtLOWER_LIMIT.Enabled And txtLOWER_LIMIT.Visible Then
         txtLOWER_LIMIT.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(Trim$(txtLOWER_LIMIT.Text)) Then
         Call MsgBox(GetMsg(Invalid_Data, Label11.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtLOWER_LIMIT.Enabled And txtLOWER_LIMIT.Visible Then
            txtLOWER_LIMIT.SetFocus
         End If
         GoTo BEFORE_EXIT
         End If
   End If
    
   If GetLenght(txtUPPER_LIMIT.Text) > 0 Then
      If CDbl(txtUPPER_LIMIT.Text) < CDbl(txtLOWER_LIMIT.Text) And CDbl(txtUPPER_LIMIT.Text) > 0 Then
         MsgBox GetMsg(Invalid_Data, "ยอดคงเหลือขั้นต่ำ", " ยอดคงเหลือขั้นต่ำต้องไม่มากกว่ายอดคงเหลือขั้นสูง"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtLOWER_LIMIT.Enabled Then
            txtLOWER_LIMIT.SetFocus
         End If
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



Private Sub txtLOWER_LIMIT_GotFocus()
On Error GoTo ErrHandle
   If txtLOWER_LIMIT.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtLOWER_LIMIT)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLOWER_LIMIT_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLOWER_LIMIT_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   If Trim$(txtLOWER_LIMIT.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtLOWER_LIMIT.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ยอดคงเหลือขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLOWER_LIMIT.Enabled = True
      txtLOWER_LIMIT.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtLOWER_LIMIT.Text)
   strTEMP = Format_Number(strTEMP, 0, True)
   If Len(strTEMP) > 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ยอดคงเหลือขั้นต่ำ", " [ตัวเลข 6 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLOWER_LIMIT.Enabled = True
      txtLOWER_LIMIT.SetFocus
      GoTo BEFORE_EXIT
   End If

   txtLOWER_LIMIT.Text = Format_Number(txtLOWER_LIMIT.Text, 0, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLOWER_LIMIT_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_code_GotFocus()
On Error GoTo ErrHandle
   If txtMAKE_CODE.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtMAKE_CODE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMAKE_CODE_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMAKE_CODE_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If

   If GetLenght(txtMAKE_CODE.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "ยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMAKE_CODE.Enabled Then
         txtMAKE_CODE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
    If Not GetMake() Then
       GoTo BEFORE_EXIT
   End If
    
    mLock.UnlockUI
    If txtPART_CODE.Enabled And txtPART_CODE.Visible Then
       txtPART_CODE.SetFocus
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMAKE_CODE_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetMake() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetMake = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtMAKE_CODE.Text)
   If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
   m705.make_code = gSASc.SASDGetValue(lngOutCode, "MAKE_CODE[0]")
   m705.MAKE_NAME = gSASc.SASDGetValue(lngOutCode, "MAKE_NAME[0]")
   m705.MAKE_ID = gSASc.SASDGetValue(lngOutCode, "MAKE_ID[0]")
   txtMAKE_NAME.Text = gSASc.SASDGetValue(lngOutCode, "MAKE_NAME[0]")

   GetMake = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMake")
   Err.Raise gErrhandler.LastErrNo, "GetMake", gErrhandler.LastErrMsg
End Function

Private Sub txtPart_code_GotFocus()
On Error GoTo ErrHandle
   If txtPART_CODE.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPART_CODE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPART_CODE_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPART_CODE_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(m705.MAKE_ID) = 0 Then
      MsgBox GetMsg(Missing_Data, "ยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMAKE_CODE.Enabled Then
         txtMAKE_CODE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(txtPART_CODE.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPART_CODE.Enabled Then
         txtPART_CODE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
         
   If Not GetData() Then
      GoTo BEFORE_EXIT
   End If
   
   Call LoadAll
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPART_CODE_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField_Except_Make()
On Error GoTo ErrHandle

   Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And (obj.name <> "txtMAKE_CODE") Then
         obj.Text = ""
      End If
   Next obj
   
   m705.MAKE_ID = ""
   m705.PART_ID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_Except_Make")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_Except_Part()
On Error GoTo ErrHandle
   
   m705.PART_ID = ""
   
   txtPART_NAME.Text = ""
   txtPART_TYPE_CODE.Text = ""
   txtPART_TYPE_NAME.Text = ""
   txtUNIT_CODE.Text = ""
   txtUNIT_SHORT_NAME.Text = ""
   txtPART_SIZE.Text = ""
   txtPART_MODEL.Text = ""
   txtWARE_HOUSE.Text = ""
   txtREMARK.Text = ""
   txtLOWER_LIMIT.Text = ""
   txtUPPER_LIMIT.Text = ""
   chkSTATUS.value = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_Except_Make")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim sPCode As String, sMID As String

   GetData = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sMID = m705.MAKE_ID
   sPCode = txtPART_CODE.Text
   'input Data
   If m705.PART_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PART_ID", m705.PART_ID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sPCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_ID", sMID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E6_GetInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   m705.INV_ID = gSASc.SASDGetValue(lngOutCode, "INV_ID[0]")
   m705.PART_ID = gSASc.SASDGetValue(lngOutCode, "PART_ID[0]")
   m705.PART_CODE = gSASc.SASDGetValue(lngOutCode, "PART_CODE[0]")
   m705.PART_NAME = gSASc.SASDGetValue(lngOutCode, "PART_NAME[0]")
   m705.PART_TYPE_CODE = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_CODE[0]")
   m705.PART_TYPE_NAME = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_NAME[0]")
   m705.UNIT_ID = gSASc.SASDGetValue(lngOutCode, "UNIT_ID[0]")
   m705.UNIT_CODE = gSASc.SASDGetValue(lngOutCode, "UNIT_CODE[0]")
   m705.UNIT_SHORT_NAME = gSASc.SASDGetValue(lngOutCode, "UNIT_SHORT_NAME[0]")
   m705.PART_SIZE = gSASc.SASDGetValue(lngOutCode, "PART_SIZE[0]")
   m705.PART_MODEL = gSASc.SASDGetValue(lngOutCode, "PART_MODEL[0]")
   m705.WARE_HOUSE = gSASc.SASDGetValue(lngOutCode, "WAREHOUSE[0]")
   m705.LOWER_LIMIT = gSASc.SASDGetValue(lngOutCode, "LOWER_LIMIT[0]")
   m705.UPPER_LIMIT = gSASc.SASDGetValue(lngOutCode, "UPPER_LIMIT[0]")
   m705.Remark = gSASc.SASDGetValue(lngOutCode, "REMARK[0]")
   m705.chkSTATUS = gSASc.SASDGetValue(lngOutCode, "STATUS[0]") = "Y"
   m705.CREATE_USER = gSASc.SASDGetValue(lngOutCode, "CREATE_USER[0]")
   'm705.CREATE_DATETIME = thaiDate(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME[0]"))
   m705.CREATE_DATETIME = gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME[0]")
   m705.UPDATE_USER = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER[0]")
   'm705.UPDATE_DATETIME = ThaiDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME[0]"))
   m705.UPDATE_DATETIME = gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME[0]")

   GetData = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub txtMake_code_Change()
On Error GoTo ErrHandle
      
      Call ClearField_Except_Make

      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMAKE_CODE_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_code_Change()
On Error GoTo ErrHandle
            
      Call ClearField_Except_Part
               
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPART_CODE_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SAVEOLD()
On Error GoTo ErrHandle

   OldtxtWARE_HOUSE = Trim$(txtWARE_HOUSE.Text)
   OldtxtREMARK = Trim$(txtREMARK.Text)
   OldtxtLOWER_LIMIT = Trim$(txtLOWER_LIMIT.Text)
   OldtxtUPPER_LIMIT = Trim$(txtUPPER_LIMIT.Text)
   OldchkSTATUS = chkSTATUS.value

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GETOLD()
On Error GoTo ErrHandle

   txtWARE_HOUSE.Text = OldtxtWARE_HOUSE
   txtREMARK.Text = OldtxtREMARK
   txtLOWER_LIMIT.Text = OldtxtLOWER_LIMIT
   txtUPPER_LIMIT.Text = OldtxtUPPER_LIMIT
   chkSTATUS.value = OldchkSTATUS

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CLEAROLD()
On Error GoTo ErrHandle

   OldtxtWARE_HOUSE = ""
   OldtxtREMARK = ""
   OldtxtLOWER_LIMIT = ""
   OldtxtUPPER_LIMIT = ""
   OldchkSTATUS = 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   If txtREMARK.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtREMARK)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtREMARK_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUPPER_LIMIT_Click()
On Error GoTo ErrHandle
   If txtUPPER_LIMIT.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtUPPER_LIMIT)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUPPER_LIMIT_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUPPER_LIMIT_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   If Trim$(txtUPPER_LIMIT.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtUPPER_LIMIT.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ยอดคงเหลือขั้นสูง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtUPPER_LIMIT.Enabled = True
      txtUPPER_LIMIT.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtUPPER_LIMIT.Text)
   strTEMP = Format_Number(strTEMP, 0, True)
   If Len(strTEMP) > 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ยอดคงเหลือขั้นสูง", " [ตัวเลข 6 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtUPPER_LIMIT.Enabled = True
      txtUPPER_LIMIT.SetFocus
      GoTo BEFORE_EXIT
   End If

   txtUPPER_LIMIT.Text = Format_Number(txtUPPER_LIMIT.Text, 0, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUPPER_LIMIT_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtWARE_HOUSE_GotFocus()
On Error GoTo ErrHandle
   If txtWARE_HOUSE.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtWARE_HOUSE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtWARE_HOUSE_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



