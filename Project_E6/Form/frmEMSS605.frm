VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS605 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7725
   ClientLeft      =   1710
   ClientTop       =   1380
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7725
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdGFMIS 
      Caption         =   "พิมพ์แนบ GFMIS"
      Height          =   375
      Left            =   8800
      TabIndex        =   36
      Top             =   6720
      Width           =   1400
   End
   Begin VB.CommandButton cmdEdit_Price 
      Caption         =   "แก้ไขราคา"
      Height          =   375
      Left            =   7380
      TabIndex        =   35
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5955
      TabIndex        =   34
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4500
      TabIndex        =   33
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8820
      TabIndex        =   37
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3060
      TabIndex        =   32
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1620
      TabIndex        =   31
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   180
      TabIndex        =   30
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "การสั่งซื้อ / สั่งจ้าง (พ.1-28)"
      Height          =   6675
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFF0E1&
         Caption         =   "เลือกแบบฟอร์ม"
         Height          =   1140
         Left            =   9540
         TabIndex        =   52
         Top             =   1170
         Width           =   1845
         Begin VB.CommandButton cmdSearchF122 
            Caption         =   "พ. 1-22"
            Height          =   370
            Left            =   135
            TabIndex        =   25
            Top             =   660
            Width           =   1515
         End
         Begin VB.CommandButton cmdSearchF101 
            Caption         =   "พ. 1-01"
            Height          =   370
            Left            =   135
            TabIndex        =   24
            Top             =   210
            Width           =   1515
         End
      End
      Begin VB.Frame Frame8 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   75
         Top             =   1050
         Width           =   11415
         Begin EMS.SmartTextBox txtREMARK1 
            Height          =   315
            Left            =   225
            TabIndex        =   17
            Top             =   180
            Width           =   4400
            _ExtentX        =   7752
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   60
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
         Begin EMS.SmartTextBox txtREMARK2 
            Height          =   315
            Left            =   225
            TabIndex        =   18
            Top             =   540
            Width           =   4400
            _ExtentX        =   7752
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   60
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
         Begin EMS.SmartTextBox txtREMARK3 
            Height          =   315
            Left            =   225
            TabIndex        =   19
            Top             =   900
            Width           =   4400
            _ExtentX        =   7752
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   60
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
         Begin EMS.SmartTextBox txtREMARK4 
            Height          =   315
            Left            =   4920
            TabIndex        =   20
            Top             =   180
            Width           =   4400
            _ExtentX        =   7752
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   60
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
         Begin EMS.SmartTextBox txtREMARK5 
            Height          =   675
            Left            =   4920
            TabIndex        =   104
            Top             =   540
            Width           =   4400
            _ExtentX        =   7752
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   2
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
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "5"
            Height          =   255
            Left            =   4695
            TabIndex        =   105
            Top             =   540
            Width           =   135
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            Height          =   255
            Left            =   -60
            TabIndex        =   79
            Top             =   180
            Width           =   195
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            Height          =   255
            Left            =   -60
            TabIndex        =   78
            Top             =   540
            Width           =   195
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            Height          =   255
            Left            =   0
            TabIndex        =   77
            Top             =   900
            Width           =   135
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            Height          =   255
            Left            =   4695
            TabIndex        =   76
            Top             =   180
            Width           =   135
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   61
         Top             =   1050
         Width           =   11415
         Begin EMS.ComboSelect cboAUTH_NAME 
            Height          =   315
            Left            =   1290
            TabIndex        =   5
            Top             =   900
            Width           =   3285
            _ExtentX        =   5794
            _ExtentY        =   556
            LockLevel       =   0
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
         Begin VB.CommandButton cmdSupplier 
            Caption         =   "..."
            Height          =   300
            Left            =   2010
            TabIndex        =   81
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin EMS.SmartTextBox txtSUPPLIER_CODE 
            Height          =   315
            Left            =   1290
            TabIndex        =   2
            Top             =   180
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtSUPPLIER_ADDRESS 
            Height          =   315
            Left            =   1290
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   540
            Width           =   7485
            _ExtentX        =   13203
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
         Begin EMS.SmartTextBox txtAUTH_POS 
            Height          =   315
            Left            =   5490
            TabIndex        =   6
            Top             =   900
            Width           =   3285
            _ExtentX        =   5794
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
         Begin EMS.SmartTextBox txtSUPPLIER_NAME 
            Height          =   315
            Left            =   2370
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   180
            Width           =   6405
            _ExtentX        =   11298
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
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4830
            TabIndex        =   65
            Top             =   900
            Width           =   885
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   915
            TabIndex        =   64
            Top             =   540
            Width           =   315
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   975
            TabIndex        =   63
            Top             =   180
            Width           =   255
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กรมทางหลวงโดย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   45
            TabIndex        =   62
            Top             =   900
            Width           =   1200
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   66
         Top             =   1050
         Width           =   11415
         Begin VB.ComboBox cboCONSIGN_PERIOD_TYPE 
            Height          =   315
            Left            =   1770
            Style           =   2  'Dropdown List
            TabIndex        =   9
            Top             =   540
            Width           =   1095
         End
         Begin EMS.SmartTextBox txtCONSIGN_LOC 
            Height          =   315
            Left            =   1320
            TabIndex        =   7
            Top             =   150
            Width           =   6795
            _ExtentX        =   11986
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
         Begin EMS.SmartTextBox txtCONSIGN_PERIOD 
            Height          =   315
            Left            =   1320
            TabIndex        =   8
            Top             =   540
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtFINE_PERCENT1 
            Height          =   315
            Left            =   2655
            TabIndex        =   10
            Top             =   930
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   100
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtFINE_PERDAY 
            Height          =   315
            Left            =   4925
            TabIndex        =   11
            Top             =   930
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   100
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtFINE_PERCENT2 
            Height          =   315
            Left            =   6900
            TabIndex        =   12
            Top             =   930
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   100
            MaxLength       =   6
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
         Begin VB.Label Label36 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ร้อยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6420
            TabIndex        =   103
            Top             =   960
            Width           =   450
         End
         Begin VB.Label Label35 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ของค่างาน ที่ยังไม่ได้รับมอบ"
            Height          =   390
            Left            =   7560
            TabIndex        =   102
            Top             =   900
            Width           =   1170
            WordWrap        =   -1  'True
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อัตราค่าปรับ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   -945
            TabIndex        =   91
            Top             =   960
            Width           =   1965
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ของค่างาน"
            Height          =   195
            Left            =   5580
            TabIndex        =   80
            Top             =   960
            Width           =   705
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "การซื้อ ในอัตราร้อยละ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   0
            TabIndex        =   71
            Top             =   960
            Width           =   2595
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "การจ้าง ในอัตราร้อยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3330
            TabIndex        =   70
            Top             =   960
            Width           =   1575
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "/"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6300
            TabIndex        =   69
            Top             =   960
            Width           =   75
         End
         Begin VB.Label Label9 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ระยะเวลาส่งมอบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   120
            TabIndex        =   68
            Top             =   570
            Width           =   1155
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานที่ส่งมอบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   300
            TabIndex        =   67
            Top             =   180
            Width           =   975
         End
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   72
         Top             =   1050
         Width           =   11415
         Begin EMS.SmartTextBox txtDESC1 
            Height          =   315
            Left            =   225
            TabIndex        =   13
            Top             =   180
            Width           =   4620
            _ExtentX        =   8149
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
         Begin EMS.SmartTextBox txtDESC2 
            Height          =   315
            Left            =   225
            TabIndex        =   14
            Top             =   540
            Width           =   4620
            _ExtentX        =   8149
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
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            Height          =   255
            Left            =   -60
            TabIndex        =   74
            Top             =   540
            Width           =   195
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            Height          =   255
            Left            =   -60
            TabIndex        =   73
            Top             =   180
            Width           =   195
         End
      End
      Begin VB.Frame Frame9 
         BackColor       =   &H00FFF0E1&
         Height          =   1365
         Left            =   120
         TabIndex        =   98
         Top             =   1050
         Width           =   11415
         Begin EMS.SmartTextBox txtGFMIS_ACC_NAME 
            Height          =   315
            Left            =   1290
            TabIndex        =   22
            Top             =   540
            Width           =   6480
            _ExtentX        =   11430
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
         Begin EMS.SmartTextBox txtGFMIS_BANK_NAME 
            Height          =   315
            Left            =   1290
            TabIndex        =   23
            Top             =   900
            Width           =   6480
            _ExtentX        =   11430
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
         Begin EMS.SmartTextBox txtGFMIS_ACC_NO 
            Height          =   315
            Left            =   1290
            TabIndex        =   21
            Top             =   195
            Width           =   2880
            _ExtentX        =   5080
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขบัญชี"
            Height          =   255
            Left            =   180
            TabIndex        =   101
            Top             =   195
            Width           =   1065
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อธนาคาร"
            Height          =   255
            Left            =   450
            TabIndex        =   100
            Top             =   900
            Width           =   795
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อบัญชี"
            Height          =   255
            Left            =   675
            TabIndex        =   99
            Top             =   555
            Width           =   570
         End
      End
      Begin VB.CommandButton cmdView1 
         Caption         =   "..."
         Height          =   300
         Left            =   4590
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   240
         Width           =   435
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายการสั่งซื้อ / สั่งจ้าง"
         Height          =   3855
         Left            =   120
         TabIndex        =   42
         Top             =   2400
         Width           =   11415
         Begin VB.Frame Frame3 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Height          =   855
            Left            =   30
            TabIndex        =   55
            Top             =   2880
            Width           =   11325
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   10065
               TabIndex        =   29
               Top             =   500
               Width           =   1230
            End
            Begin EMS.SmartTextBox txtQUANTITY 
               Height          =   315
               Left            =   5580
               TabIndex        =   27
               TabStop         =   0   'False
               Top             =   525
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               InputStyle      =   1
               MaxValue        =   999999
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
            Begin EMS.SmartTextBox txtPRICE 
               Height          =   315
               Left            =   7575
               TabIndex        =   28
               Top             =   525
               Width           =   1020
               _ExtentX        =   1799
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   16777215
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   9999999.99
               MaxLength       =   12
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
            Begin EMS.SmartTextBox txtTOTAL_PRICE 
               Height          =   315
               Left            =   8625
               TabIndex        =   56
               TabStop         =   0   'False
               Top             =   525
               Width           =   1395
               _ExtentX        =   2461
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               MaxValue        =   999999999.99
               MaxLength       =   14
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
            Begin EMS.SmartTextBox txtPARTNAME 
               Height          =   315
               Left            =   2790
               TabIndex        =   84
               TabStop         =   0   'False
               Top             =   525
               Width           =   2220
               _ExtentX        =   3916
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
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
            Begin EMS.SmartTextBox txtMAKECODE 
               Height          =   315
               Left            =   975
               TabIndex        =   85
               TabStop         =   0   'False
               Top             =   135
               Width           =   570
               _ExtentX        =   1005
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtMAKENAME 
               Height          =   315
               Left            =   1575
               TabIndex        =   86
               TabStop         =   0   'False
               Top             =   135
               Width           =   3435
               _ExtentX        =   6059
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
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
            Begin EMS.SmartTextBox txtPARTCODE 
               Height          =   315
               Left            =   975
               TabIndex        =   87
               TabStop         =   0   'False
               Top             =   525
               Width           =   1800
               _ExtentX        =   3175
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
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
            Begin EMS.SmartTextBox txtTOT_AMOUNT_REAL 
               Height          =   315
               Left            =   9915
               TabIndex        =   82
               TabStop         =   0   'False
               Top             =   45
               Width           =   1395
               _ExtentX        =   2461
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   9999999
               MaxLength       =   12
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
            Begin EMS.SmartTextBox txtDESCRIPTION 
               Height          =   315
               Left            =   975
               TabIndex        =   89
               TabStop         =   0   'False
               Top             =   525
               Width           =   4035
               _ExtentX        =   7117
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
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
            Begin EMS.SmartTextBox txtTOT_AMOUNT_COLUMN 
               Height          =   315
               Left            =   7440
               TabIndex        =   95
               TabStop         =   0   'False
               Top             =   45
               Width           =   1395
               _ExtentX        =   2461
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   9999999
               MaxLength       =   12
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
            Begin VB.Label Label31 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาสินค้า"
               Height          =   255
               Left            =   6345
               TabIndex        =   96
               Top             =   75
               Width           =   1005
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รายละเอียด"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   150
               TabIndex        =   90
               Top             =   540
               Width           =   810
            End
            Begin VB.Label Label22 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมราคาจริง"
               Height          =   255
               Left            =   8820
               TabIndex        =   83
               Top             =   75
               Width           =   1005
            End
            Begin VB.Label lblData 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสยี่ห้อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   345
               TabIndex        =   88
               Top             =   180
               Width           =   585
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   -90
               TabIndex        =   59
               Top             =   525
               Width           =   1050
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   4980
               TabIndex        =   58
               Top             =   555
               Width           =   555
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาจริง หน่วยละ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   6085
               TabIndex        =   57
               Top             =   555
               Width           =   1455
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2595
            Left            =   60
            TabIndex        =   26
            Top             =   240
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   4577
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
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
            FormatStyle(1)  =   "frmEMSS605.frx":0000
            FormatStyle(2)  =   "frmEMSS605.frx":015C
            FormatStyle(3)  =   "frmEMSS605.frx":020C
            FormatStyle(4)  =   "frmEMSS605.frx":02C0
            FormatStyle(5)  =   "frmEMSS605.frx":0398
            FormatStyle(6)  =   "frmEMSS605.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS605.frx":0530
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   7080
         Style           =   1  'Graphical
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF128_NO 
         Height          =   315
         Left            =   2460
         TabIndex        =   0
         Top             =   240
         Width           =   2085
         _ExtentX        =   3678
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
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9675
         TabIndex        =   43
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
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtUpdateUser 
         Height          =   315
         Left            =   6390
         TabIndex        =   44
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
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   3660
         TabIndex        =   45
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
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtCreateUser 
         Height          =   315
         Left            =   645
         TabIndex        =   46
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
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtRef 
         Height          =   315
         Left            =   8640
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   240
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin MSMask.MaskEdBox mskF128_DATE 
         Height          =   300
         Left            =   6030
         TabIndex        =   1
         Top             =   240
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtVAT 
         Height          =   315
         Left            =   10305
         TabIndex        =   92
         TabStop         =   0   'False
         Top             =   585
         Width           =   360
         _ExtentX        =   635
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtVAT_TYPE 
         Height          =   315
         Left            =   8640
         TabIndex        =   97
         TabStop         =   0   'False
         Top             =   585
         Width           =   1620
         _ExtentX        =   2858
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
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   120
         TabIndex        =   60
         Top             =   690
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   661
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.Label Label30 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   10575
         TabIndex        =   94
         Top             =   615
         Width           =   255
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ภาษี"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   8235
         TabIndex        =   93
         Top             =   615
         Width           =   345
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างถึง"
         Height          =   255
         Left            =   8130
         TabIndex        =   51
         Top             =   270
         Width           =   435
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   120
         TabIndex        =   50
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2940
         TabIndex        =   49
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8730
         TabIndex        =   48
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5595
         TabIndex        =   47
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5640
         TabIndex        =   41
         Top             =   270
         Width           =   315
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบสั่งซื้อ / สั่งจ้าง / สัญญาเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   270
         TabIndex        =   39
         Top             =   270
         Width           =   2085
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10260
      TabIndex        =   54
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10260
      TabIndex        =   38
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS605"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS605"
Private Const FORM_TITLE = "การสั่งซื้อ / สั่งจ้าง (พ.1-28)"
Private Const SCREEN_ID = "EMSS605"
Private mSCREEN_NO As String

Public Event UnloadForm()

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Dim mavarData() As Variant
Dim mRowCount As Long

Private lost_focus_supplier As String

Private Const CBO_CONSIGN_PERIOD_TYPE_W As Integer = 0
Private Const CBO_CONSIGN_PERIOD_TYPE_N As Integer = 1
Private Const CONSIGN_PERIOD_TYPE_W As String = "W"
Private Const CONSIGN_PERIOD_TYPE_N As String = "N"
Private Const CONSIGN_PERIOD_TYPE_W_DESC As String = "วันทำการ"
Private Const CONSIGN_PERIOD_TYPE_N_DESC As String = "วัน"

Private Const CONST_NO = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_SHORT_NAME = 2
Private Const CONST_MAKE_CODE = 3
Private Const CONST_PART_CODE = 4
Private Const CONST_PART_NAME = 5
Private Const CONST_PRICE = 6
Private Const CONST_TOTAL_PRICE = 7
Private Const CONST_F128_ID = 8
Private Const CONST_PART_ID = 9
Private Const CONST_MAKE_ID = 10
Private Const CONST_MAKE_NAME = 11
Private Const CONST_UNIT_ID = 12
Private Const CONST_UNIT_CODE = 13
Private Const CONST_REMARK = 14
Private Const CONST_COL_COUNT = 15

Private Const SERVICE_CONST_NO = 0
Private Const SERVICE_CONST_QUANTITY = 1
Private Const SERVICE_CONST_UNIT = 2
Private Const SERVICE_CONST_DOH_NO = 3
Private Const SERVICE_CONST_DESCRIPTION = 4
Private Const SERVICE_CONST_PRICE = 5
Private Const SERVICE_CONST_TOTAL_PRICE = 6
Private Const SERVICE_CONST_F128_ID = 7
Private Const SERVICE_CONST_SERVICE_PRIVATE_ID = 8
Private Const SERVICE_CONST_SEQ_NO = 9
Private Const SERVICE_CONST_COL_COUNT = 10

'ข้อมูล showdata all
Private msDoc_no As String
Private msDoc_date As String
Private msMoney_type As String

Private Type TypeInput_Stack
   F128_ID As String
   F122_ID As String
   F122_NO As String
   F101_ID As String
   F101_NO As String
   Org_ID As String
   Org_Code As String
   Org_Name As String
   BUDGET_TYPE As String
   SUPPLIER_ID As String
   SUPPLIER_CODE As String
   supplier_name As String
   SUPPLIER_ADDRESS As String
   f128_no As String
   f128_date As String
   Req_Type As String
   PROCURE_METHOD As String
   AUTH_NAME As String
   AUTH_POS As String
   TOT_AMOUNT As String
   CONSIGN_LOC As String
   CONSIGN_PERIOD As String
   CONSIGN_PERIOD_TYPE As String
   FINE_PERCENT As String
   FINE_PERDAY As String
   DESC1 As String
   DESC2 As String
   REMARK1 As String
   REMARK2 As String
   REMARK3 As String
   REMARK4 As String
   DOC_STATUS As String
   VAT_TYPE As String
   VAT_RATE As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
   UPDATEPRICE_USER As String
   UPDATEPRICE_DATETIME As String
   '
   PART_ID As String
   PART_CODE As String
   PART_NAME As String
   MAKE_ID As String
   make_code As String
   MAKE_NAME As String
   UNIT_ID As String
   UNIT_CODE As String
   UNIT_SHORT_NAME As String
   QUANTITY As String
   PRICE As String
   REMARK As String
   TOTAL_PRICE As String
   COL_TOTAL_PRICE As String
   unit As String
   Description As String
   
   VAT_AMOUNT As String
   TOT_AMOUNT_NOVAT As String
   
   BOOK_NO As String
   BOOK_NAME As String
   BANK_NAME As String
   REMARK5 As String
   
End Type

Private mF128_605 As TypeInput_Stack
Private OldmF128_605 As TypeInput_Stack

Private ROW_DETAIL As Long
Private ROW_SERVICE As Long

Private pDETAIL_PART_ID() As String
Private pDETAIL_UNIT_ID() As String
Private pDETAIL_QUANTITY() As String
Private pDETAIL_PRICE() As String
Private lngDETAIL_NUM_ROWS As Long
Private pSERVICE_DESCRIPTION() As String
Private pSERVICE_UNIT() As String
Private pSERVICE_QUANTITY() As String
Private pSERVICE_PRICE() As String
Private lngSERVICE_NUM_ROWS As Long
Private OldcboCONSIGN_PERIOD_TYPE As String
Private OldcboAUTH_NAME As String
Private OldtxtAUTH_POS As String
Private OldtxtTOT_AMOUNT_REAL As String
Private OldtxtCONSIGN_LOC As String
Private OldtxtCONSIGN_PERIOD As String
Private OldtxtCreateDate As String
Private OldtxtCreateUser As String
Private Oldtxtdesc1 As String
Private OldtxtDESC2 As String
Private OldtxtF128_NO As String
Private OldtxtFINE_PERCENT1 As String
Private OldtxtFINE_PERCENT2 As String
Private OldtxtFINE_PERDAY As String
Private oldtxtMakeCode As String
Private oldtxtMakeName As String
Private OldtxtPARTCODE As String
Private OldtxtPARTNAME As String
Private OldtxtPRICE As String
Private OldtxtQUANTITY As String
Private OldtxtRef As String
Private OldtxtREMARK1 As String
Private OldtxtREMARK2 As String
Private OldtxtREMARK3 As String
Private OldtxtREMARK4 As String
Private OldtxtREMARK5 As String
Private OldtxtSUPPLIER_ADDRESS As String
Private OldtxtSUPPLIER_CODE As String
Private OldtxtSUPPLIER_NAME As String
Private OldtxtTOTAL_PRICE As String
Private OldtxtUpdateDate As String
Private OldtxtUpdateUser As String
Private OldmskF128_DATE As String

Private OldtxtGFMIS_ACC_NO As String
Private OldtxtGFMIS_ACC_NAME As String
Private OldtxtGFMIS_BANK_NAME As String

Private lost_focus_f128_no As String
Private lCLICKED_TAB As Long
Private OLD_lCLICKED_TAB As Long
Private mOld_Doc_no As String

Private mBlnAddFromWarning As Boolean

Public Property Let AddFromWarning(ByVal pData As Boolean)
   mBlnAddFromWarning = pData
End Property

Public Function SetDataFromWarning(ByVal pF101Id As String, ByVal pF101No As String, ByVal pReqType As String, ByVal pExpectDate As String, ByVal pExpectDateType As String) As Boolean
On Error GoTo ErrHandle
   SetDataFromWarning = False
   
   iModeOld = iMode
   iMode = Add
   Call ClearAll
   Call Clear_mF128_605
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call SetButton_Pre_Add
   
   mF128_605.F101_ID = pF101Id
   txtRef.Text = pF101No
   mF128_605.Req_Type = pReqType
   gCurrReq_Type = mF128_605.Req_Type
   mF128_605.PROCURE_METHOD = gProcureMethod.Deal 'D
   txtCONSIGN_PERIOD.Text = pExpectDate
   cboCONSIGN_PERIOD_TYPE.listindex = DecodeConsignPeriodType(pExpectDateType)
   
   Call PreCondition
   
   txtSUPPLIER_ADDRESS.Text = ""
   txtSUPPLIER_CODE.Text = ""
   txtSUPPLIER_NAME.Text = ""
   mF128_605.SUPPLIER_ADDRESS = ""
   mF128_605.SUPPLIER_CODE = ""
   mF128_605.SUPPLIER_ID = ""
   mF128_605.supplier_name = ""
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      Call Get_Data_F101_D
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      Call Get_Data_F101_Service
   End If
   Call SetButton_Can_Add
   
   SetDataFromWarning = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDataFromWarning")
   Err.Raise gErrhandler.LastErrNo, "SetDataFromWarning", gErrhandler.LastErrMsg
End Function

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskF128_DATE)
   If Not Get_Vat Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdEdit_price_Click()
On Error GoTo ErrHandle
Dim sDetail As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการแก้ไขราคาหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI
      If cmdEdit_Price.Enabled And cmdEdit_Price.Visible Then
         cmdEdit_Price.SetFocus
      Else
         txtF128_NO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call SaveOld
   Screen.MousePointer = vbHourglass
   
   If MyEditPriceClick Then
      mLock.UnlockUI
      'cmdEdit_Price.Enabled = False
      'cmdSave.SetFocus
      txtF128_NO.SetFocus
   Else
      Call GetOld
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_price_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
Dim RowCount As Long
Dim i As Long
Dim iRow As Long
Dim dtotal As Double
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPRICE.Text) = "0.00" Then
      MsgBox "ราคาจริงต้องมากกว่าศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtPRICE.SetFocus
      GoTo BEFORE_EXIT
   End If
   
      
      ''Call SaveOld
      ''mCGridEx.Rebind
      ''Call GetOld
      
      iRow = grdData.row
      txtPRICE.Text = ChangeFormat(Trim$(txtPRICE.Text))
      txtTOTAL_PRICE.Text = Format_Number(CStr((CDbl(txtQUANTITY.Text) * CDbl(txtPRICE.Text))), 2, True)
      
         'PRICE
         If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
             mCArray(iRow, CONST_PRICE) = Format_Number(Trim$(txtPRICE.Text), 2, True)
         Else
             mCArray(iRow, SERVICE_CONST_PRICE) = Format_Number(Trim$(txtPRICE.Text), 2, True)
         End If
            
         'TOTAL_PRICE
         If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
             mCArray(iRow, CONST_TOTAL_PRICE) = Format_Number(Trim$(txtTOTAL_PRICE.Text), 2, True)
         Else
             mCArray(iRow, SERVICE_CONST_TOTAL_PRICE) = Format_Number(Trim$(txtTOTAL_PRICE.Text), 2, True)
         End If
                  
             
         dtotal = 0
         RowCount = grdData.RowCount
            
         For i = 1 To RowCount
             If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
                dtotal = dtotal + CDbl(mCArray(i, CONST_TOTAL_PRICE))
             Else
                dtotal = dtotal + CDbl(mCArray(i, SERVICE_CONST_TOTAL_PRICE))
             End If
         Next
         
         '19/04/2548
         'txtTOT_AMOUNT_REAL.Text = Format_Number(Trim$(CStr(dtotal)), 2, True)
         txtTOT_AMOUNT_COLUMN.Text = Format_Number(Trim$(CStr(dtotal)), 2, True)
         'mF128_605.COL_TOTAL_PRICE = txtTOT_AMOUNT_REAL.Text
         mF128_605.COL_TOTAL_PRICE = txtTOT_AMOUNT_COLUMN.Text
         '19/04/2548
         
         mCGridEx.Rebind
         
         grdData.row = iRow
         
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

Private Sub cmdExit_Click()
   
''   Me.Hide
   RaiseEvent UnloadForm
   Unload Me
   frmMain.lblScreenName.Caption = ("เมนูหลัก")

End Sub

Public Function Login() As Boolean
   
   Login = True
   
End Function

Private Sub cmdGFMIS_Click()
On Error GoTo ErrHandle
Dim mclsArray As ClsReport
Dim sCoh_no As String
Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF605_2
   
   Set mclsArray.VSPrinter = frmPreview.mSVSP


   Call mclsArray.AddParam(txtF128_NO.Text, "F128_NO")
   Call mclsArray.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
   Call mclsArray.AddParam(gUser.Org_ID, "ORG_ID")
   
   Set frmGFMIS.ClsReport = mclsArray
   frmGFMIS.Show vbModal
   
'############# Preview Report ################
'   If Not mclsArray.Previews(errcode) Then GoTo BEFORE_EXIT
   
'############# Show Report ################
'   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGFMIS_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim mclsArray As ClsReport
Dim sCoh_no As String
Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ' New Select Print Date
   Dim frm605p As frmEMSS605p
   Set frm605p = New frmEMSS605p
   frm605p.Show vbModal
   
   If Not frm605p.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If

'#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF603
   
   Set mclsArray.VSPrinter = frmPreview.mSVSP
   
   Call mclsArray.AddParam(txtF128_NO.Text, "F128_NO")
   Call mclsArray.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
   Call mclsArray.AddParam(gUser.Org_ID, "ORG_ID")
   Call mclsArray.AddParam(frm605p.P_PRINT_DATE, "PRINT_DATE")
   
'############# Preview Report ################
   If Not mclsArray.Previews(Errcode) Then
      If Not mclsArray.Previews(Errcode) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)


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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      iModeOld = iMode
            
      frmEMSS624.Show vbModal, Me
      If frmEMSS624.Choose Then
         
         lost_focus_f128_no = ""
         mF128_605.F128_ID = frmEMSS624.gF128_ID
         mF128_605.f128_no = frmEMSS624.gF128_NO
         txtF128_NO.Text = frmEMSS624.gF128_NO
         lost_focus_f128_no = Trim$(txtF128_NO.Text)
         mF128_605.f128_date = DateDMY2YMD(frmEMSS624.gF128_DATE)
         mF128_605.SUPPLIER_ID = frmEMSS624.gSUPPLIER_ID
         mF128_605.SUPPLIER_CODE = frmEMSS624.gSUPPLIER_CODE
         mF128_605.supplier_name = frmEMSS624.gSUPPLIER_NAME
         mF128_605.Req_Type = frmEMSS624.gREQ_TYPE
         gCurrReq_Type = mF128_605.Req_Type
         mF128_605.PROCURE_METHOD = frmEMSS624.gPROCURE_METHOD
         mF128_605.DOC_STATUS = frmEMSS624.gDOC_STATUS
         mF128_605.VAT_TYPE = frmEMSS624.gVAT_TYPE
         mF128_605.VAT_RATE = frmEMSS624.gVAT_RATE
               
         Call LoadData
         grdData.row = 1
         Call grdData_RowColChange(1, 1)
         grdData.RowSelected(0) = True
         Call SelectData
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         
      Else
         iMode = iModeOld
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         
      End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS624)
   Set frmEMSS624 = Nothing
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

Private Sub cmdView1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
            
   iModeOld = iMode
            
   frmEMSS624.Show vbModal, Me
   If frmEMSS624.Choose Then
      
      lost_focus_f128_no = ""
      mF128_605.F128_ID = frmEMSS624.gF128_ID
      mF128_605.f128_no = frmEMSS624.gF128_NO
      txtF128_NO.Text = frmEMSS624.gF128_NO
      lost_focus_f128_no = Trim$(txtF128_NO.Text)
      mF128_605.f128_date = DateDMY2YMD(frmEMSS624.gF128_DATE)
      mF128_605.SUPPLIER_ID = frmEMSS624.gSUPPLIER_ID
      mF128_605.SUPPLIER_CODE = frmEMSS624.gSUPPLIER_CODE
      mF128_605.supplier_name = frmEMSS624.gSUPPLIER_NAME
      mF128_605.Req_Type = frmEMSS624.gREQ_TYPE
      gCurrReq_Type = mF128_605.Req_Type
      mF128_605.PROCURE_METHOD = frmEMSS624.gPROCURE_METHOD
      mF128_605.DOC_STATUS = frmEMSS624.gDOC_STATUS
      mF128_605.VAT_TYPE = frmEMSS624.gVAT_TYPE
      mF128_605.VAT_RATE = frmEMSS624.gVAT_RATE
            
      Call LoadData
'      If mF128_605.PROCURE_METHOD = "Q" Then
'         Call SetInput_F122
'      End If
      If Len(mF128_605.F122_ID) > 0 Then
         Call SetInput_F122
      End If
      
      grdData.row = 1
      Call grdData_RowColChange(1, 1)
      grdData.RowSelected(0) = True
      Call SelectData
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      
   Else
      iMode = iModeOld
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS624)
   Set frmEMSS624 = Nothing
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


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   Call Refresh_Tab_Control(Me)
  
   If mBlnAddFromWarning Then
      mLock.UnlockUI
      If txtF128_NO.Enabled Then
         txtF128_NO.SetFocus
      End If
      
      mBlnAddFromWarning = False
   End If
   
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

   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdView1.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdGFMIS.tag = "PRINT_GFMIS"
   cmdEdit_Price.tag = "EDIT"
      
   Call InitForm_Style(Me, True, True)
   Call initGrid

   lost_focus_f128_no = ""
   lost_focus_supplier = ""
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   Call AddItem
   cboCONSIGN_PERIOD_TYPE.listindex = 0
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)

   mOld_Doc_no = ""
   Call InitTab
   Call ForeverLocked
   
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   
   cboAUTH_NAME.Clone = gCboOfficer
   cboAUTH_NAME.LockLevel = cbsOffice
   
     
   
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
Private Function InitTab()
On Error GoTo ErrHandle
   SmartTab1.AddMenu ("สั่งซื้อ/สั่งจ้าง")
   SmartTab1.AddMenu ("ข้อตกลง")
   SmartTab1.AddMenu ("รายละเอียด")
   SmartTab1.AddMenu ("หมายเหตุ")
   SmartTab1.AddMenu ("GFMIS")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True

   Frame5.BackColor = COLOR_TAB_PANEL
   Frame6.BackColor = COLOR_TAB_PANEL
   Frame7.BackColor = COLOR_TAB_PANEL
   Frame8.BackColor = COLOR_TAB_PANEL
   Frame9.BackColor = COLOR_TAB_PANEL
   Frame4.BackColor = COLOR_TAB_PANEL
   Frame3.BackColor = COLOR_TAB_PANEL
   Frame2.BackColor = COLOR_TAB_PANEL
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitTab")
   Err.Raise gErrhandler.LastErrNo, "InitTab", gErrhandler.LastErrMsg
End Function
Private Sub AddItem()
   
   cboCONSIGN_PERIOD_TYPE.AddItem ("วันทำการ")
   cboCONSIGN_PERIOD_TYPE.AddItem ("วัน")
   
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter) 'NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)  'QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 2, jgexAlignLeft) 'UNIT_SHORT_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter) 'MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft) 'PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการพัสดุ", 6, jgexAlignLeft) 'PART_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 3, jgexAlignRight) 'PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา (รวม)", 3, jgexAlignRight) 'TOTAL_PRICE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F128_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'PART_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'REMARK

   m_TotalWidth = 22

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

   lblData(0).Visible = True
   txtMakeCode.Visible = True
   txtMakeName.Visible = True
   Label13.Visible = True
   txtPartCode.Visible = True
   txtPartName.Visible = True
   lblData(1).Visible = False
   txtDESCRIPTION.Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub InitGrid_Service()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter) 'NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight) 'QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft) 'UNIT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter) 'DOH_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft) 'DESCRIPTION
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 3, jgexAlignRight) 'PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา (รวม)", 3, jgexAlignRight) 'TOTAL_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F128_ID

   m_TotalWidth = 21

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(SERVICE_CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

   lblData(0).Visible = False
   txtMakeCode.Visible = False
   txtMakeName.Visible = False
   Label13.Visible = False
   txtPartCode.Visible = False
   txtPartName.Visible = False
   lblData(1).Visible = True
   txtDESCRIPTION.Visible = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid_Service")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub PreCondition()
On Error GoTo ErrHandle
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      Call initGrid
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      Call InitGrid_Service
   Else
      Call initGrid
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PreCondition")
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
   
   iModeOld = iMode
   iMode = Add
   Call ClearAll
   Call Clear_mF128_605
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
''   If mF122_603.F122_ID = "" Then
''      Call ClearField
''   End If
   Call SetButton_Pre_Add
   
   If txtF128_NO.Enabled Then
      txtF128_NO.SetFocus
   End If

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

Private Sub SetButton_Pre_Add()
On Error GoTo ErrHandle
   
   cboAUTH_NAME.Locked = True
   
   txtAUTH_POS.Locked = True
   txtTOT_AMOUNT_REAL.Locked = True
   txtTOT_AMOUNT_COLUMN.Locked = True
   txtCONSIGN_LOC.Locked = True
   txtCONSIGN_PERIOD.Locked = True
   txtCreateDate.Locked = True
   txtCreateUser.Locked = True
   txtDESC1.Locked = True
   txtDESC2.Locked = True
   txtFINE_PERCENT1.Locked = True
   txtFINE_PERCENT2.Locked = True
   txtFINE_PERDAY.Locked = True
   txtMakeCode.Locked = True
   txtMakeName.Locked = True
   txtPartCode.Locked = True
   txtPartName.Locked = True
   txtPRICE.Locked = True
   txtQUANTITY.Locked = True
   txtREMARK1.Locked = True
   txtREMARK2.Locked = True
   txtREMARK3.Locked = True
   txtREMARK4.Locked = True
   txtREMARK5.Locked = True
   txtSUPPLIER_ADDRESS.Locked = True
   txtSUPPLIER_CODE.Locked = True
   txtSUPPLIER_NAME.Locked = True
   txtTOTAL_PRICE.Locked = True
   txtUpdateDate.Locked = True
   txtUpdateUser.Locked = True
   cmdSupplier.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_Pre_Add")
   Err.Raise gErrhandler.LastErrNo, "SetButton_Pre_Add", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton_Can_Add()
On Error GoTo ErrHandle

   
   cboAUTH_NAME.Locked = False
   txtAUTH_POS.Locked = False
   txtTOT_AMOUNT_REAL.Locked = False
   txtTOT_AMOUNT_COLUMN.Locked = False
   txtCONSIGN_LOC.Locked = False
   txtCONSIGN_PERIOD.Locked = False
   txtCreateDate.Locked = False
   txtCreateUser.Locked = False
   txtDESC1.Locked = False
   txtDESC2.Locked = False
   txtFINE_PERCENT1.Locked = False
   txtFINE_PERCENT2.Locked = False
   txtFINE_PERDAY.Locked = False
   txtMakeCode.Locked = False
   txtMakeName.Locked = False
   txtPartCode.Locked = False
   txtPartName.Locked = False
   txtPRICE.Locked = False
   txtQUANTITY.Locked = False
   txtREMARK1.Locked = False
   txtREMARK2.Locked = False
   txtREMARK3.Locked = False
   txtREMARK4.Locked = False
   txtREMARK5.Locked = False
   txtSUPPLIER_ADDRESS.Locked = False
   txtSUPPLIER_CODE.Locked = False
   txtSUPPLIER_NAME.Locked = False
   txtTOTAL_PRICE.Locked = True
   txtUpdateDate.Locked = False
   txtUpdateUser.Locked = False
   cmdSupplier.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_Can_Add")
   Err.Raise gErrhandler.LastErrNo, "SetButton_Can_Add", gErrhandler.LastErrMsg
End Sub

Private Sub SetInput_F122()
On Error GoTo ErrHandle

   cmdSupplier.Enabled = False
   txtSUPPLIER_CODE.Locked = True
   
   cmdEditDetail.Enabled = False
   txtPRICE.Locked = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInput_F122")
   Err.Raise gErrhandler.LastErrNo, "SetInput_F122", gErrhandler.LastErrMsg
End Sub

Private Sub SetInput_F101()
On Error GoTo ErrHandle
   
   cmdEditDetail.Enabled = True
   txtPRICE.Locked = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInput_F101")
   Err.Raise gErrhandler.LastErrNo, "SetInput_F101", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = edit Then
      'Call ClearAll
      Call GetOld
      Call GetOld_mF128_605
      Call LoadData
      iMode = iModeOld
      iModeOld = edit
   ElseIf iMode = Add Then
      Call ClearAll
      mLock.UnlockUI
      txtF128_NO.SetFocus
      iMode = Initial
   End If
   
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
   End If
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
Dim iRow As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iRow = grdData.row

   iModeOld = iMode
   iMode = edit
   
   Call SaveOld
   Call SaveOld_mF128_605
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   cmdEdit.Enabled = False
   
'   grdData.Row = iRow
'   Call SelectData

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

Private Sub ForeverLocked()
On Error GoTo ErrHandle
   
   txtPartCode.Locked = True
   txtPartCode.Enabled = False
   txtPartName.Locked = True
   txtPartName.Enabled = False
   txtMakeCode.Locked = True
   txtMakeCode.Enabled = False
   txtMakeName.Locked = True
   txtMakeName.Enabled = False
   txtVAT_TYPE.Locked = True
   txtVAT_TYPE.Enabled = False
   txtVAT.Locked = True
   txtVAT.Enabled = False
   txtRef.Locked = True
   txtRef.Enabled = False
   txtCreateUser.Locked = True
   txtCreateUser.Enabled = False
   txtCreateDate.Locked = True
   txtCreateDate.Enabled = False
   txtUpdateUser.Locked = True
   txtUpdateUser.Enabled = False
   txtUpdateDate.Locked = True
   txtUpdateDate.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   Err.Raise gErrhandler.LastErrNo, "ForeverLocked", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
    Select Case p_iActMode
        Case Initial
            For Each obj In Me
               If TypeOf obj Is SmartTextBox Then
                  obj.Enabled = False
                  obj.Locked = True
               End If
               If TypeOf obj Is OptionButton Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is CheckBox Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is ComboSelect Then
                  obj.Locked = True
               End If
            Next obj

            cmdView1.Enabled = cBoolTag(cmdView1.tag)
            cmdSearchF101.Enabled = False
            cmdSearchF122.Enabled = False
            
            txtF128_NO.Enabled = True
            txtF128_NO.Locked = False
            mskF128_DATE.Enabled = False
            cmdDate(0).Enabled = False
            txtTOT_AMOUNT_REAL.Enabled = False
            txtTOT_AMOUNT_COLUMN.Enabled = False
            cmdEditDetail.Enabled = False
            cmdSupplier.Enabled = False
            cmdEdit_Price.Enabled = False
            cmdEdit_Price.Visible = False
            
            If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
               
               txtFINE_PERCENT1.Enabled = True
               Label10.ForeColor = &HFF0000
               txtFINE_PERCENT2.Enabled = False
               Label11.ForeColor = &H0&
               txtFINE_PERDAY.Enabled = False
               Label14.ForeColor = &H0&
               
            ElseIf gCurrReq_Type = gFlagForRepair.Private Then
            
               txtFINE_PERCENT1.Enabled = False
               Label10.ForeColor = &H0&
               txtFINE_PERCENT2.Enabled = True
               Label11.ForeColor = &HFF0000
               txtFINE_PERDAY.Enabled = True
               Label14.ForeColor = &HFF0000
               
            End If
            
            grdData.Enabled = True
          
            txtMakeCode.Locked = True
            txtMakeName.Locked = True
            txtPartName.Locked = True
            txtPartCode.Locked = True
            txtTOTAL_PRICE.Locked = True
            txtQUANTITY.Enabled = False
            txtQUANTITY.Locked = True
            
            cboCONSIGN_PERIOD_TYPE.Locked = True
            
            Call ClearField_Except("txtF128_NO")
            
            txtVAT_TYPE.Enabled = False
            txtVAT.Enabled = False
            cmdGFMIS.Visible = False
         
        Case Add
            For Each obj In Me
               If TypeOf obj Is SmartTextBox Then
                  obj.Enabled = True
                  obj.Locked = False
               End If
               If TypeOf obj Is OptionButton Then
                  obj.Enabled = True
               End If
               If TypeOf obj Is CheckBox Then
                  obj.Enabled = True
               End If
               If TypeOf obj Is ComboSelect Then
                  obj.Locked = False
               End If
            Next obj

            cmdView1.Enabled = False
            cmdSearchF101.Enabled = True
            cmdSearchF122.Enabled = True
            
            txtSUPPLIER_ADDRESS.Enabled = False
            txtSUPPLIER_NAME.Enabled = False
            txtF128_NO.Enabled = True
            mskF128_DATE.Enabled = True
            cmdDate(0).Enabled = True
            txtTOT_AMOUNT_REAL.Enabled = False
            txtTOT_AMOUNT_COLUMN.Enabled = False
            
            'cmdEditDetail.Enabled = True
            If Len(mF128_605.F122_ID) > 0 Then
               cmdEditDetail.Enabled = False
            Else
               cmdEditDetail.Enabled = True
            End If
            
            cmdSupplier.Enabled = True
            cmdEdit_Price.Enabled = False
            cmdEdit_Price.Visible = False
                        
            If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
               txtFINE_PERCENT1.Enabled = True
               Label10.ForeColor = &HFF0000
               txtFINE_PERCENT2.Enabled = False
               Label11.ForeColor = &H0&
               txtFINE_PERDAY.Enabled = False
               Label14.ForeColor = &H0&
            ElseIf gCurrReq_Type = gFlagForRepair.Private Then
               txtFINE_PERCENT1.Enabled = False
               Label10.ForeColor = &H0&
               txtFINE_PERCENT2.Enabled = True
               Label11.ForeColor = &HFF0000
               txtFINE_PERDAY.Enabled = True
               Label14.ForeColor = &HFF0000
            End If
            
            grdData.Enabled = True
            
            txtMakeCode.Locked = True
            txtMakeName.Locked = True
            txtPartName.Locked = True
            txtPartCode.Locked = True
            txtTOTAL_PRICE.Locked = True
            txtQUANTITY.Enabled = False
            txtQUANTITY.Locked = True
            
'            If mF128_605.PROCURE_METHOD = "Q" Then
'               Call SetInput_F122
'            End If
            If Len(mF128_605.F122_ID) > 0 Then
               Call SetInput_F122
            End If
      
            cboCONSIGN_PERIOD_TYPE.Locked = False
                        
            ClearField
            
            txtVAT_TYPE.Enabled = False
            txtVAT.Enabled = False
            cmdGFMIS.Visible = False
        
        Case edit
            For Each obj In Me
               If TypeOf obj Is SmartTextBox Then
                  obj.Enabled = True
                  obj.Locked = False
               End If
               If TypeOf obj Is OptionButton Then
                  obj.Enabled = True
               End If
               If TypeOf obj Is CheckBox Then
                  obj.Enabled = True
               End If
               If TypeOf obj Is ComboSelect Then
                  obj.Locked = False
               End If
            Next obj
            
            cmdSearchF101.Enabled = False
            cmdSearchF122.Enabled = False
        
            txtSUPPLIER_ADDRESS.Enabled = False
            txtSUPPLIER_NAME.Enabled = False
            txtF128_NO.Enabled = True
            txtF128_NO.Locked = False
            mskF128_DATE.Enabled = True
            cmdDate(0).Enabled = True
            txtTOT_AMOUNT_REAL.Enabled = False
            txtTOT_AMOUNT_COLUMN.Enabled = False
            cmdSupplier.Enabled = True
            grdData.Enabled = True
            cmdEdit_Price.Enabled = False
            cmdEdit_Price.Visible = False
            If mF128_605.DOC_STATUS = "Y" Then
               txtPRICE.Locked = True
            End If
            
            If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
               txtFINE_PERCENT1.Enabled = True
               Label10.ForeColor = &HFF0000
               txtFINE_PERCENT2.Enabled = False
               Label11.ForeColor = &H0&
               txtFINE_PERDAY.Enabled = False
               Label14.ForeColor = &H0&
            ElseIf gCurrReq_Type = gFlagForRepair.Private Then
               txtFINE_PERCENT1.Enabled = False
               Label10.ForeColor = &H0&
               txtFINE_PERCENT2.Enabled = True
               Label11.ForeColor = &HFF0000
               txtFINE_PERDAY.Enabled = True
               Label14.ForeColor = &HFF0000
            End If
            
            If grdData.ItemCount > 0 Then
               'cmdEditDetail.Enabled = True
               If Len(mF128_605.F122_ID) > 0 Then
                  cmdEditDetail.Enabled = False
               Else
                  cmdEditDetail.Enabled = True
               End If
            End If
            
            txtMakeCode.Locked = True
            txtMakeName.Locked = True
            txtPartName.Locked = True
            txtPartCode.Locked = True
            txtTOTAL_PRICE.Locked = True
            txtQUANTITY.Enabled = False
            txtQUANTITY.Locked = True
            
'            If mF128_605.PROCURE_METHOD = "Q" Then
'               Call SetInput_F122
'            End If
            If Len(mF128_605.F122_ID) > 0 Then
               Call SetInput_F122
            End If
      
            cboCONSIGN_PERIOD_TYPE.Locked = False
            cmdView1.Enabled = False
            
            txtVAT_TYPE.Enabled = False
            txtVAT.Enabled = False
            cmdGFMIS.Visible = False
            
        Case Ready
            For Each obj In Me
               If TypeOf obj Is SmartTextBox Then
                  obj.Enabled = True
                  obj.Locked = True
               End If
               If TypeOf obj Is OptionButton Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is CheckBox Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is ComboSelect Then
                  obj.Locked = True
               End If
            Next obj
            
            txtSUPPLIER_ADDRESS.Enabled = False
            txtSUPPLIER_NAME.Enabled = False
                        
            txtF128_NO.Enabled = True
            txtF128_NO.Locked = False
            mskF128_DATE.Enabled = False
            cmdDate(0).Enabled = False
            txtTOT_AMOUNT_REAL.Enabled = False
            txtTOT_AMOUNT_COLUMN.Enabled = False
            cmdEditDetail.Enabled = False
            cmdSupplier.Enabled = False
            grdData.Enabled = True
            
            
            If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
               txtFINE_PERCENT1.Enabled = True
               Label10.ForeColor = &HFF0000
               txtFINE_PERCENT2.Enabled = False
               Label11.ForeColor = &H0&
               txtFINE_PERDAY.Enabled = False
               Label14.ForeColor = &H0&
               cmdEdit_Price.Enabled = True And cBoolTag(cmdEdit_Price.tag)
               cmdEdit_Price.Visible = True And cBoolTag(cmdEdit_Price.tag)
            ElseIf gCurrReq_Type = gFlagForRepair.Private Then
               txtFINE_PERCENT1.Enabled = False
               Label10.ForeColor = &H0&
               txtFINE_PERCENT2.Enabled = True
               Label11.ForeColor = &HFF0000
               txtFINE_PERDAY.Enabled = True
               Label14.ForeColor = &HFF0000
               cmdEdit_Price.Enabled = False
               cmdEdit_Price.Visible = False
            End If
            
            txtMakeCode.Locked = True
            txtMakeName.Locked = True
            txtPartName.Locked = True
            txtPartCode.Locked = True
            txtTOTAL_PRICE.Locked = True
            txtQUANTITY.Enabled = False
            txtQUANTITY.Locked = True
            
            cboCONSIGN_PERIOD_TYPE.Locked = True
            cmdView1.Enabled = True
        
            txtVAT_TYPE.Enabled = False
            txtVAT.Enabled = False
            cmdGFMIS.Visible = True
            
        Case Else
            'MsgBox "NO CASE"

   End Select
BEFORE_EXIT:
   Call ForeverLocked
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
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next
   
   Exit Sub

End Sub
Private Sub ClearField_Except(TEMP_TEXT As String)
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) And obj.Name <> TEMP_TEXT Then
           obj.Text = ""
       End If
   Next
   
   Exit Sub

End Sub


Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   
   Call SmartTab1.UsrTabTerminate_EX
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS605 = Nothing
''   frmMainMenu.Show
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF128_DATE_GotFocus()
On Error GoTo ErrHandle
   If mskF128_DATE.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskF128_DATE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF128_DATE_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub mskF128_DATE_LostFocus()
'On Error GoTo ErrHandle
'   If mskF128_DATE.Text <> "" Then
'      If Not Validate_Date_MaskEd(mskF128_DATE, Label6.Caption, True) Then
'         mLock.UnlockUI
'         mskF128_DATE.Enabled = True
'         mskF128_DATE.SetFocus
'         GoTo BEFORE_EXIT
'      Else
'            If Not Get_Vat Then
'               GoTo BEFORE_EXIT
'            End If
'      End If
'   End If
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mskF128_DATE_LostFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub SmartTab1_Click(Index As Integer)
   
Select Case Index
   Case 0
      lCLICKED_TAB = 0
      Frame5.Visible = True
      Frame6.Visible = False
      Frame7.Visible = False
      Frame8.Visible = False
      Frame9.Visible = False
   Case 1
      lCLICKED_TAB = 1
      Frame5.Visible = False
      Frame6.Visible = True
      Frame7.Visible = False
      Frame8.Visible = False
      Frame9.Visible = False
   Case 2
      lCLICKED_TAB = 2
      Frame5.Visible = False
      Frame6.Visible = False
      Frame7.Visible = True
      Frame8.Visible = False
      Frame9.Visible = False
   Case 3
      lCLICKED_TAB = 3
      Frame5.Visible = False
      Frame6.Visible = False
      Frame7.Visible = False
      Frame8.Visible = True
      Frame9.Visible = False
   Case 4
      lCLICKED_TAB = 4
      Frame5.Visible = False
      Frame6.Visible = False
      Frame7.Visible = False
      Frame8.Visible = False
      Frame9.Visible = True
End Select
   
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sBudget_Type As String
Dim sORG_ID As String
Dim sCode As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim strTEMP As String
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim sQUANTITY As String
Dim sPrice As String
Dim dblCOL_TOTAL_PRICE As Double


   LoadData = False
   
''   mCArray.Clear
''   mCGridEx.Rebind
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   sBudget_Type = gCurrBudgetEquipType
   sORG_ID = gUser.Org_ID
   
   If Trim$(txtF128_NO.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F128_NO", Trim$(txtF128_NO.Text)) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   If sBudget_Type <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   End If
   
   If sORG_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E6_GetF128", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "ใบสั่งซื้อ / สั่งจ้าง / สัญญาเลขที่") Then GoTo BEFORE_EXIT
   

   '#################### OUTPUT ######################
   '0
   mF128_605.F128_ID = gSASc.SASDGetValue(rcode, "F128_ID")
   mF128_605.F101_ID = gSASc.SASDGetValue(rcode, "F101_ID")
   mF128_605.F101_NO = gSASc.SASDGetValue(rcode, "F101_NO")
   mF128_605.F122_ID = gSASc.SASDGetValue(rcode, "F122_ID")
   txtRef.Text = mF128_605.F101_NO
   mF128_605.Org_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   mF128_605.Org_Code = gSASc.SASDGetValue(rcode, "ORG_CODE")
   mF128_605.Org_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")
   '5
   mF128_605.BUDGET_TYPE = gSASc.SASDGetValue(rcode, "BUDGET_TYPE")
   mF128_605.f128_no = gSASc.SASDGetValue(rcode, "F128_NO")
   lost_focus_f128_no = ""
   txtF128_NO.Text = mF128_605.f128_no
   lost_focus_f128_no = Trim$(txtF128_NO.Text)
   mF128_605.f128_date = gSASc.SASDGetValue(rcode, "F128_DATE")
   mF128_605.Req_Type = gSASc.SASDGetValue(rcode, "REQ_TYPE")
   
   'SUPPLIER
   mF128_605.SUPPLIER_ID = gSASc.SASDGetValue(rcode, "SUPPLIER_ID")
   mF128_605.SUPPLIER_CODE = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE")
   mF128_605.supplier_name = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME")
   txtSUPPLIER_NAME.Text = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME")
   mF128_605.SUPPLIER_ADDRESS = gSASc.SASDGetValue(rcode, "ADDRESS")
   txtSUPPLIER_ADDRESS.Text = gSASc.SASDGetValue(rcode, "ADDRESS")
   lost_focus_supplier = Trim$(txtSUPPLIER_CODE.Text)
   
   
   gCurrReq_Type = mF128_605.Req_Type
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      txtFINE_PERCENT1.Enabled = True
      Label10.ForeColor = &HFF0000
      txtFINE_PERCENT2.Enabled = False
      Label11.ForeColor = &H0&
      txtFINE_PERDAY.Enabled = False
      Label14.ForeColor = &H0&
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      txtFINE_PERCENT1.Enabled = False
      Label10.ForeColor = &H0&
      txtFINE_PERCENT2.Enabled = True
      Label11.ForeColor = &HFF0000
      txtFINE_PERDAY.Enabled = True
      Label14.ForeColor = &HFF0000
   End If
   
   mF128_605.PROCURE_METHOD = gSASc.SASDGetValue(rcode, "PROCURE_METHOD")
   '10
   mF128_605.AUTH_NAME = gSASc.SASDGetValue(rcode, "AUTH_NAME")
   mF128_605.AUTH_POS = gSASc.SASDGetValue(rcode, "AUTH_POS")
   mF128_605.TOT_AMOUNT = gSASc.SASDGetValue(rcode, "TOT_AMOUNT")
   mF128_605.CONSIGN_LOC = gSASc.SASDGetValue(rcode, "CONSIGN_LOC")
   mF128_605.CONSIGN_PERIOD = gSASc.SASDGetValue(rcode, "CONSIGN_PERIOD")
   '15
   mF128_605.CONSIGN_PERIOD_TYPE = gSASc.SASDGetValue(rcode, "CONSIGN_PERIOD_TYPE")
   mF128_605.FINE_PERCENT = Format_Number(gSASc.SASDGetValue(rcode, "FINE_PERCENT"), 2, True)
   mF128_605.FINE_PERDAY = Format_Number(gSASc.SASDGetValue(rcode, "FINE_PERDAY"), 2, True)
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      txtFINE_PERCENT1.Text = mF128_605.FINE_PERCENT
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      txtFINE_PERCENT2.Text = mF128_605.FINE_PERCENT
      txtFINE_PERDAY.Text = mF128_605.FINE_PERDAY
   End If
   
   mF128_605.DESC1 = gSASc.SASDGetValue(rcode, "DESC1")
   mF128_605.DESC2 = gSASc.SASDGetValue(rcode, "DESC2")
   '20
   mF128_605.REMARK1 = gSASc.SASDGetValue(rcode, "REMARK1")
   mF128_605.REMARK2 = gSASc.SASDGetValue(rcode, "REMARK2")
   mF128_605.REMARK3 = gSASc.SASDGetValue(rcode, "REMARK3")
   mF128_605.REMARK4 = gSASc.SASDGetValue(rcode, "REMARK4")
   mF128_605.REMARK5 = gSASc.SASDGetValue(rcode, "REMARK5")
   mF128_605.DOC_STATUS = gSASc.SASDGetValue(rcode, "DOC_STATUS")
   '25
   mF128_605.VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE")
   mF128_605.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE")
   
'   case Private ให้ GetVat 24/01/2549
'   If gCurrReq_Type = gFlagForRepair.Private Then
'      mF128_605.VAT_TYPE = ""
'      mF128_605.VAT_RATE = ""
'   End If
   
   '18/04/2548
   If mF128_605.VAT_TYPE = "N" Then
      txtVAT_TYPE.Text = "ไม่อยู่ในระบบ VAT"
   ElseIf mF128_605.VAT_TYPE = "E" Then
      txtVAT_TYPE.Text = "ราคาไม่รวม VAT"
   ElseIf mF128_605.VAT_TYPE = "V" Then
      txtVAT_TYPE.Text = "ราคารวม VAT"
   End If
   txtVAT.Text = mF128_605.VAT_RATE
   '18/04/2548
      
   '19/04/2548
   mF128_605.VAT_AMOUNT = gSASc.SASDGetValue(rcode, "VAT_AMOUNT")
   mF128_605.TOT_AMOUNT_NOVAT = gSASc.SASDGetValue(rcode, "TOT_AMOUNT_NOVAT")
   
   txtGFMIS_ACC_NO.Text = gSASc.SASDGetValue(rcode, "GFMIS_ACC_NO")
   
   txtGFMIS_ACC_NAME.Text = gSASc.SASDGetValue(rcode, "GFMIS_ACC_NAME")
   txtGFMIS_BANK_NAME.Text = gSASc.SASDGetValue(rcode, "GFMIS_BANK_NAME")
   '19/04/2548
      
   txtCreateUser.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   '30
   
   txtUpdateDate.Text = ThaiDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   mF128_605.UPDATEPRICE_USER = gSASc.SASDGetValue(rcode, "UPDATEPRICE_USER")
   mF128_605.UPDATEPRICE_DATETIME = ThaiDate(gSASc.SASDGetValue(rcode, "UPDATEPRICE_DATETIME"))
   '33
      
   mF128_605.SUPPLIER_ID = gSASc.SASDGetValue(rcode, "SUPPLIER_ID")
   mF128_605.SUPPLIER_CODE = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE")
   mF128_605.supplier_name = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME")
   

   'INITGRID
      Call PreCondition
   
      'OUTPUT RELATION
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
      RowCount = val(sData)
      
      'DETAIL
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         ReDim pData(CONST_COL_COUNT - 1) As String
      
         mF128_605.COL_TOTAL_PRICE = ""
         dblCOL_TOTAL_PRICE = 0
         For i = 0 To RowCount - 1
   
            'pData(CONST_NO) = i + 1 'NO
            pData(CONST_NO) = gSASc.SASDGetValue(rcode, "F128_ORDER_N" & "[" & i & "]") 'F128_ORDER_N
            
            If gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]") = "" Then
               sQUANTITY = "0"
               pData(CONST_QUANTITY) = "0" 'QUANTITY
            Else
               sQUANTITY = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]") 'QUANTITY
               pData(CONST_QUANTITY) = Format_Number(sQUANTITY, 0, True) 'QUANTITY
            End If
            'pData(CONST_QUANTITY) = Format_Number(gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]"), 0, True) 'QUANTITY
            
            pData(CONST_UNIT_SHORT_NAME) = gSASc.SASDGetValue(rcode, "UNIT_SHORT_NAME" & "[" & i & "]") 'UNIT_SHORT_NAME
            pData(CONST_PART_CODE) = gSASc.SASDGetValue(rcode, "PART_CODE" & "[" & i & "]") 'PART_CODE
            pData(CONST_PART_NAME) = gSASc.SASDGetValue(rcode, "PART_NAME" & "[" & i & "]") 'PART_NAME
            
            If gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]") = "" Then
               sPrice = "0.00"
               pData(CONST_PRICE) = "0.00"
            Else
               sPrice = gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]") 'PRICE
               pData(CONST_PRICE) = Format_Number(sPrice, 2, True) 'PRICE
            End If
            'pData(CONST_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]"), 2, True) 'PRICE
            
'            sQuantity = pData(CONST_QUANTITY)
'            sPrice = pData(CONST_PRICE)
            dblCOL_TOTAL_PRICE = dblCOL_TOTAL_PRICE + CDbl(Format_Number(CStr(CDbl(sQUANTITY) * CDbl(sPrice)), 2, True)) 'COL_TOTAL_PRICE
            pData(CONST_TOTAL_PRICE) = Format_Number(CStr(CDbl(sQUANTITY) * CDbl(sPrice)), 2, True)  'TOTAL_PRICE
                     
            pData(CONST_F128_ID) = gSASc.SASDGetValue(rcode, "F128_ID" & "[" & i & "]") 'F128_ID
            pData(CONST_PART_ID) = gSASc.SASDGetValue(rcode, "PART_ID" & "[" & i & "]") 'PART_ID
            pData(CONST_PART_CODE) = gSASc.SASDGetValue(rcode, "PART_CODE" & "[" & i & "]") 'PART_CODE
            pData(CONST_MAKE_ID) = gSASc.SASDGetValue(rcode, "MAKE_ID" & "[" & i & "]") 'MAKE_ID
            pData(CONST_MAKE_CODE) = gSASc.SASDGetValue(rcode, "MAKE_CODE" & "[" & i & "]") 'MAKE_CODE
            pData(CONST_MAKE_NAME) = gSASc.SASDGetValue(rcode, "MAKE_NAME" & "[" & i & "]") 'MAKE_NAME
            
            pData(CONST_UNIT_ID) = gSASc.SASDGetValue(rcode, "UNIT_ID" & "[" & i & "]") 'UNIT_ID
            pData(CONST_UNIT_CODE) = gSASc.SASDGetValue(rcode, "UNIT_CODE" & "[" & i & "]") 'UNIT_CODE
            pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]") 'REMARK
                    
            mCArray.Add pData
   
         Next i
         mF128_605.COL_TOTAL_PRICE = Format_Number(CStr(dblCOL_TOTAL_PRICE), 2, True)
      
      'SERVICE
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         ReDim pData(SERVICE_CONST_COL_COUNT - 1) As String
      
         mF128_605.COL_TOTAL_PRICE = ""
         dblCOL_TOTAL_PRICE = 0
         For i = 0 To RowCount - 1
   
            'pData(SERVICE_CONST_NO) = i + 1 'NO
            pData(SERVICE_CONST_NO) = gSASc.SASDGetValue(rcode, "F128_ORDER_N" & "[" & i & "]") 'F128_ORDER_N
            
            If gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]") = "" Then
               sQUANTITY = "0"
               pData(SERVICE_CONST_QUANTITY) = "0"
            Else
               sQUANTITY = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]") 'QUANTITY
               pData(SERVICE_CONST_QUANTITY) = Format_Number(sQUANTITY, 0, True) 'QUANTITY
            End If
            'pData(SERVICE_CONST_QUANTITY) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]") 'QUANTITY
            
            pData(SERVICE_CONST_UNIT) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]") 'UNIT
            pData(SERVICE_CONST_DOH_NO) = Format_MachineEx(gSASc.SASDGetValue(rcode, "DOH_NO" & "[" & i & "]"))  'DOH_NO
            pData(SERVICE_CONST_DESCRIPTION) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]") 'DESCRIPTION
            pData(SERVICE_CONST_SERVICE_PRIVATE_ID) = gSASc.SASDGetValue(rcode, "SERVICE_PRIVATE_ID" & "[" & i & "]") 'SERVICE_PRIVATE_ID
            pData(SERVICE_CONST_SEQ_NO) = gSASc.SASDGetValue(rcode, "SEQ_NO" & "[" & i & "]")  'SEQ_NO
            
            If gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]") = "" Then
               sPrice = "0.00"
               pData(SERVICE_CONST_PRICE) = "0.00"
            Else
               sPrice = gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]") 'PRICE
               pData(SERVICE_CONST_PRICE) = Format_Number(sPrice, 2, True) 'PRICE
            End If
            'pData(SERVICE_CONST_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]"), 2, True) 'PRICE
            
'            sQuantity = pData(SERVICE_CONST_QUANTITY)
'            sPrice = pData(SERVICE_CONST_PRICE)
            dblCOL_TOTAL_PRICE = dblCOL_TOTAL_PRICE + CDbl(Format_Number(CStr(CDbl(sQUANTITY) * CDbl(sPrice)), 2, True)) 'COL_TOTAL_PRICE
            pData(SERVICE_CONST_TOTAL_PRICE) = Format_Number(CStr(CDbl(sQUANTITY) * CDbl(sPrice)), 2, True)  'TOTAL_PRICE
                     
            pData(SERVICE_CONST_F128_ID) = gSASc.SASDGetValue(rcode, "F128_ID" & "[" & i & "]") 'F128_ID
                                
            mCArray.Add pData
   
         Next i
         mF128_605.COL_TOTAL_PRICE = Format_Number(CStr(dblCOL_TOTAL_PRICE), 2, True)
      End If

      mCGridEx.Rebind

      LoadData = True

BEFORE_EXIT:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ChangeFormat(str As String) As String
On Error GoTo ErrHandle

   If Trim$(str) = "" Then
      ChangeFormat = "0.00"
   ElseIf Trim$(str) = "0" Then
      ChangeFormat = "0.00"
   Else
      ChangeFormat = Format_Number(Trim$(str), 2, True)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeFormat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
'############################## SelectData #################################'
Private Sub SelectData()
On Error GoTo ErrHandle
Dim strTEMP As String

   If grdData.row = -1 Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount > 0 Then
         If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
               With grdData
                  mF128_605.QUANTITY = mCArray.data(grdData.RowIndex(grdData.row), CONST_QUANTITY)
                  txtQUANTITY.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_QUANTITY)
                  If Trim$(txtQUANTITY.Text) <> "" Then
                     txtQUANTITY.Text = Format_Number(txtQUANTITY.Text, 0, True)
                  End If
                  
                  mF128_605.UNIT_SHORT_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNIT_SHORT_NAME)
                  
                  mF128_605.make_code = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_CODE)
                  txtMakeCode.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_CODE)
                  
                  mF128_605.PART_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_NAME)
                  txtPartName.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_NAME)
                  
                  mF128_605.PRICE = mCArray.data(grdData.RowIndex(grdData.row), CONST_PRICE)
                  txtPRICE.Text = ChangeFormat(mCArray.data(grdData.RowIndex(grdData.row), CONST_PRICE))
                              
                  mF128_605.TOTAL_PRICE = mCArray.data(grdData.RowIndex(grdData.row), CONST_TOTAL_PRICE)
                  txtTOTAL_PRICE.Text = ChangeFormat(mCArray.data(grdData.RowIndex(grdData.row), CONST_TOTAL_PRICE))
                  
                  mF128_605.F128_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_F128_ID)
                  mF128_605.PART_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_ID)
                  
                  mF128_605.PART_CODE = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_CODE)
                  txtPartCode.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_CODE)
                  
                  mF128_605.MAKE_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_ID)
                  
                  mF128_605.MAKE_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_NAME)
                  txtMakeName.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_NAME)
                  
                  mF128_605.UNIT_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNIT_ID)
                  mF128_605.UNIT_CODE = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNIT_CODE)
                  mF128_605.REMARK = mCArray.data(grdData.RowIndex(grdData.row), CONST_REMARK)
               End With
               
               
               txtFINE_PERCENT1.Enabled = True
               Label10.ForeColor = &HFF0000
               txtFINE_PERCENT2.Enabled = False
               Label11.ForeColor = &H0&
               txtFINE_PERDAY.Enabled = False
               Label14.ForeColor = &H0&
               
                              
               txtFINE_PERCENT1.Text = mF128_605.FINE_PERCENT
               'txtFINE_PERCENT2.Text = mF128_605.FINE_PERCENT
               'txtFINE_PERDAY.Text = mF128_605.FINE_PERDAY
               
               '14/10/04
               txtFINE_PERCENT2.Text = ""
               txtFINE_PERDAY.Text = ""
               '14/10/04
               
               
         ElseIf gCurrReq_Type = gFlagForRepair.Private Then
                  With grdData
                     mF128_605.QUANTITY = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_QUANTITY)
                     txtQUANTITY.Text = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_QUANTITY)
                     If Trim$(txtQUANTITY.Text) <> "" Then
                        txtQUANTITY.Text = Format_Number(txtQUANTITY.Text, 0, True)
                     End If
                     
                     
                     mF128_605.unit = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_UNIT)
                     
                     mF128_605.Description = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_DESCRIPTION)
                     'txtMAKECODE.Text = mCArray.data(grdData.RowIndex(grdData.Row), SERVICE_CONST_DESCRIPTION)
                     
                     mF128_605.PRICE = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_PRICE)
                     txtPRICE.Text = ChangeFormat(mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_PRICE))
                                 
                     mF128_605.TOTAL_PRICE = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_TOTAL_PRICE)
                     txtTOTAL_PRICE.Text = ChangeFormat(mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_TOTAL_PRICE))
                     
                     mF128_605.F128_ID = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_F128_ID)
                     
                  End With
                  
                  txtFINE_PERCENT1.Enabled = False
                  Label10.ForeColor = &H0&
                  txtFINE_PERCENT2.Enabled = True
                  Label11.ForeColor = &HFF0000
                  txtFINE_PERDAY.Enabled = True
                  Label14.ForeColor = &HFF0000
                  
                                    
                  'txtFINE_PERCENT1.Text = mF128_605.FINE_PERCENT
                  txtFINE_PERCENT2.Text = mF128_605.FINE_PERCENT
                  txtFINE_PERDAY.Text = mF128_605.FINE_PERDAY
                  '14/10/04
                  txtFINE_PERCENT1.Text = ""
                  '14/10/04
                  
                  
         End If
      
            If mF128_605.f128_date = "__/__/____" Then
               mskF128_DATE.Text = gConstMskDate
            Else
               mskF128_DATE.Text = ThaiDate(mF128_605.f128_date)
            End If
            mF128_605.SUPPLIER_ID = mF128_605.SUPPLIER_ID
            lost_focus_supplier = ""
            txtSUPPLIER_CODE.Text = mF128_605.SUPPLIER_CODE
            lost_focus_supplier = txtSUPPLIER_CODE.Text
            
            
            If mF128_605.SUPPLIER_ID = "" Or mF128_605.supplier_name = "" _
               Or mF128_605.SUPPLIER_ADDRESS = "" Then
               Call Get_Supplier
            End If
            txtCONSIGN_LOC.Text = mF128_605.CONSIGN_LOC
            txtCONSIGN_PERIOD.Text = mF128_605.CONSIGN_PERIOD
            strTEMP = mF128_605.CONSIGN_PERIOD_TYPE
            If strTEMP = "W" Then
               cboCONSIGN_PERIOD_TYPE.listindex = 0
            Else
               cboCONSIGN_PERIOD_TYPE.listindex = 1
            End If
                        
            txtDESC1.Text = mF128_605.DESC1
            txtDESC2.Text = mF128_605.DESC2
            txtREMARK1.Text = mF128_605.REMARK1
            txtREMARK2.Text = mF128_605.REMARK2
            txtREMARK3.Text = mF128_605.REMARK3
            txtREMARK4.Text = mF128_605.REMARK4
            txtREMARK5.Text = mF128_605.REMARK5
            
      '      txtSUPPLIER_NAME.Text = mF128_605.SUPPLIER_NAME
      '      txtSuppiler_address.Text = mF128_605.SUPPLIER_ADDRESS
      '      If mF128_605.VAT_TYPE = "V" Then
      '         optInVat(0).Value = True
      '         optNotInVat(0).Value = False
      '      ElseIf mF128_605.VAT_TYPE = "N" Then
      '         optInVat(0).Value = False
      '         optNotInVat(0).Value = True
      '      Else
      '         optInVat(0).Value = True
      '         optNotInVat(0).Value = False
      '      End If
             
             '19/04/2548
             'txtTOT_AMOUNT_REAL.Text = mF128_605.COL_TOTAL_PRICE
             txtTOT_AMOUNT_COLUMN.Text = mF128_605.COL_TOTAL_PRICE
             '19/04/2548
             cboAUTH_NAME.TextStamp (mF128_605.AUTH_NAME)
             txtAUTH_POS.Text = mF128_605.AUTH_POS
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub grdData_Click()
On Error GoTo ErrHandle
    
      Call SelectData_InGrid
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

     Call SelectData_InGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'############################## Get_Supplier #################################'
Private Function Get_Supplier() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sSUPPLIER_CODE As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim strTEMP As String
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSTATUS As String
Dim sPrvName As String
Dim pData() As String

   Get_Supplier = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtSUPPLIER_CODE.Text) = "" Then
      GoTo BEFORE_EXIT
   End If
   
   sSUPPLIER_CODE = Trim$(txtSUPPLIER_CODE.Text)
   sSTATUS = "Y"
   
   If sSUPPLIER_CODE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_CODE", sSUPPLIER_CODE) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_GetSupplier", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            MsgBox pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   'OUTPUT
   mF128_605.SUPPLIER_ID = gSASc.SASDGetValue(rcode, "SUPPLIER_ID" & "[" & i & "]")
   mF128_605.SUPPLIER_CODE = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
   mF128_605.supplier_name = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
   txtSUPPLIER_NAME.Text = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
   sPrvName = gSASc.SASDGetValue(rcode, "PRV_NAME" & "[" & i & "]")
   mF128_605.SUPPLIER_ADDRESS = gSASc.SASDGetValue(rcode, "ADDRESS" & "[" & i & "]") & CStr(IIf(sPrvName <> "", " " & sPrvName, ""))
   txtSUPPLIER_ADDRESS.Text = mF128_605.SUPPLIER_ADDRESS
   lost_focus_supplier = Trim$(txtSUPPLIER_CODE.Text)
   
   txtGFMIS_ACC_NO.Text = gSASc.SASDGetValue(rcode, "BOOK_NO" & "[" & i & "]")
   txtGFMIS_ACC_NAME.Text = gSASc.SASDGetValue(rcode, "BOOK_NAME" & "[" & i & "]")
   txtGFMIS_BANK_NAME.Text = gSASc.SASDGetValue(rcode, "BANK_NAME" & "[" & i & "]")
   
   Get_Supplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Supplier")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Sub cmdSearchF101_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm622 As frmEMSS622
   Set frm622 = New frmEMSS622
   
'   If gAccImplementFlag Then
'      frm622.lREQ_STATUS = "E"
'   Else
      frm622.lDOC_STATUS = "N"
'   End If
   frm622.lPROCURE_METHOD = gProcureMethod.Deal
   frm622.gFLAG_FOR_F128 = "Y"
   
   frm622.Show vbModal, Me
   If frm622.gConfirm Then
      mF128_605.F101_ID = frm622.gF101_ID
      txtRef.Text = frm622.gF101_NO
      mF128_605.Req_Type = frm622.gREQ_TYPE
      gCurrReq_Type = mF128_605.Req_Type
      mF128_605.PROCURE_METHOD = gProcureMethod.Deal 'D
      txtCONSIGN_PERIOD.Text = frm622.gEXPECT_DATE
      cboCONSIGN_PERIOD_TYPE.listindex = DecodeConsignPeriodType(frm622.gEXPECT_DATE_TYPE)
      
      Call PreCondition
      
      txtSUPPLIER_ADDRESS.Text = ""
      txtSUPPLIER_CODE.Text = ""
      txtSUPPLIER_NAME.Text = ""
      mF128_605.SUPPLIER_ADDRESS = ""
      mF128_605.SUPPLIER_CODE = ""
      mF128_605.SUPPLIER_ID = ""
      mF128_605.supplier_name = ""
      
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         Call Get_Data_F101_D
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         Call Get_Data_F101_Service
      End If
      
      Call SetButton_Can_Add
      Call SetInput_F101
   End If

BEFORE_EXIT:
   Call Unload(frm622)
   Set frm622 = Nothing
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchF101_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearchF122_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm623 As frmEMSS623
   Set frm623 = New frmEMSS623
   
'   If gAccImplementFlag Then
'       frm623.lF101_PROCURE_METHOD = gProcureMethod.Quotation
'       frm623.lF101_REQ_STATUS = "E"
'   Else
      frm623.lSTATUS = gSTATUS_CANCEL
      frm623.lFLAG_QUALIFY = gSTATUS_OK
      'frm623.lCheckBoxStatus = True
'   End If
   frm623.gFLAG_FOR_F128 = "Y"
   
   frm623.Show vbModal, Me
   If frm623.Choose Then
      mF128_605.F122_ID = frm623.gF122_ID
      mF128_605.F122_NO = frm623.gF122_NO
      mF128_605.F101_ID = frm623.gF101_ID
      mF128_605.F101_NO = frm623.gF101_NO
      txtCONSIGN_PERIOD.Text = frm623.gEXPECT_DATE
      cboCONSIGN_PERIOD_TYPE.listindex = DecodeConsignPeriodType(frm623.gEXPECT_DATE_TYPE)
      txtRef.Text = mF128_605.F101_NO
      mF128_605.Req_Type = frm623.gREQ_TYPE
      gCurrReq_Type = mF128_605.Req_Type
      'mF128_605.PROCURE_METHOD = "Q"
      mF128_605.PROCURE_METHOD = frm623.gPROCURE_METHOD
      Call PreCondition
      'COMMENT BY TAWEEWAT 06/09/2547 ซ้ำกันเวลากดปุ่ม search  พ. 1-01
'      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
'         Call Get_Data_F101_D(False)
'      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
'         Call Get_Data_F101_Service(False)
'      End If
      
      Call Get_F122
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         Call Get_Data_F122_D
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         Call Get_Data_F122_Service
      End If
      
      Call SetButton_Can_Add
      Call SetInput_F122
      
      grdData.Enabled = True
      
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frm623)
   Set frm623 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchF128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'############################## Get_Data_F101_D #################################'
Private Function Get_Data_F101_D(Optional ByVal isRebind As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim dblCOL_TOTAL_PRICE As Double
Dim sTEMP As String
Dim sQUANTITY As String
Dim sLast_price As String
Dim sQuotation_price As String

   Get_Data_F101_D = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If mF128_605.F101_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F101_ID", mF128_605.F101_ID) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   If Not CallService(gSASc, "E6_LstF101_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            MsgBox pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
      
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
   
   ReDim pData(CONST_COL_COUNT - 1) As String


   'OUTPUT
   ReDim pDETAIL_PART_ID(RowCount) As String
   ReDim pDETAIL_UNIT_ID(RowCount) As String
   ReDim pDETAIL_QUANTITY(RowCount) As String
   ReDim pDETAIL_PRICE(RowCount) As String
   
   ROW_DETAIL = 0
   dblCOL_TOTAL_PRICE = 0
   For i = 0 To RowCount - 1
      pData(CONST_NO) = gSASc.SASDGetValue(rcode, "F101_ORDER_N" & "[" & i & "]")
      pData(CONST_QUANTITY) = Format_Number(gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]"), 0, True)
      sQUANTITY = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
      pData(CONST_UNIT_SHORT_NAME) = gSASc.SASDGetValue(rcode, "UNIT_SHORT_NAME" & "[" & i & "]")
      pData(CONST_MAKE_CODE) = gSASc.SASDGetValue(rcode, "MAKE_CODE" & "[" & i & "]")
      pData(CONST_PART_CODE) = gSASc.SASDGetValue(rcode, "PART_CODE" & "[" & i & "]")
      pData(CONST_PART_NAME) = gSASc.SASDGetValue(rcode, "PART_NAME" & "[" & i & "]")
      pData(CONST_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "QUOTATION_PRICE" & "[" & i & "]"), 2, True)
      sQuotation_price = gSASc.SASDGetValue(rcode, "QUOTATION_PRICE" & "[" & i & "]")
         
      'sTEMP = Format_Number(CStr((CDbl(sQUANTITY) * CDbl(sLast_price))), 2, True)
      sTEMP = Format_Number(CStr((CDbl(sQUANTITY) * CDbl(sQuotation_price))), 2, True)
      pData(CONST_TOTAL_PRICE) = Format_Number(sTEMP, 2, True)
      dblCOL_TOTAL_PRICE = dblCOL_TOTAL_PRICE + CDbl(sTEMP)
      
      pData(CONST_F128_ID) = gSASc.SASDGetValue(rcode, "F128_ID" & "[" & i & "]")
      pData(CONST_PART_ID) = gSASc.SASDGetValue(rcode, "PART_ID" & "[" & i & "]")
      pData(CONST_MAKE_ID) = gSASc.SASDGetValue(rcode, "MAKE_ID" & "[" & i & "]")
      pData(CONST_MAKE_NAME) = gSASc.SASDGetValue(rcode, "MAKE_NAME" & "[" & i & "]")
      pData(CONST_UNIT_ID) = gSASc.SASDGetValue(rcode, "UNIT_ID" & "[" & i & "]")
      pData(CONST_UNIT_CODE) = gSASc.SASDGetValue(rcode, "UNIT_CODE" & "[" & i & "]")
      pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
         
      'pDETAIL
      pDETAIL_PART_ID(i + 1) = gSASc.SASDGetValue(rcode, "PART_ID" & "[" & i & "]")
      pDETAIL_UNIT_ID(i + 1) = gSASc.SASDGetValue(rcode, "UNIT_ID" & "[" & i & "]")
      pDETAIL_QUANTITY(i + 1) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
      pDETAIL_PRICE(i + 1) = gSASc.SASDGetValue(rcode, "QUOTATION_PRICE" & "[" & i & "]")
      ROW_DETAIL = ROW_DETAIL + 1
      
      mCArray.Add pData
      
   Next i
      
   lngDETAIL_NUM_ROWS = ROW_DETAIL
   txtTOT_AMOUNT_REAL.Locked = False
   txtTOT_AMOUNT_COLUMN.Locked = False
      
   '21/04/2548
   mF128_605.VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE")
   mF128_605.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE")
    
   If mF128_605.VAT_TYPE = "N" Then
      txtVAT_TYPE.Text = "ไม่อยู่ในระบบ VAT"
   ElseIf mF128_605.VAT_TYPE = "E" Then
      txtVAT_TYPE.Text = "ราคาไม่รวม VAT"
   Else
      txtVAT_TYPE.Text = "ราคารวม VAT"
   End If
   txtVAT.Text = mF128_605.VAT_RATE

   txtTOT_AMOUNT_COLUMN.Text = Format_Number(CStr(dblCOL_TOTAL_PRICE), 2, True)
   mF128_605.COL_TOTAL_PRICE = Trim$(txtTOT_AMOUNT_COLUMN.Text)
      
   If isRebind Then
      mCGridEx.Rebind
   End If
      
   Get_Data_F101_D = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Data_F101_D")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
'############################## Get_Data_F101_Service #################################'
Private Function Get_Data_F101_Service(Optional ByVal isRebind As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim dblCOL_TOTAL_PRICE As Double
Dim sTEMP As String
Dim sQUANTITY As String
Dim sLast_price As String
Dim sQuotation_price As String

   Get_Data_F101_Service = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If mF128_605.F101_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F101_ID", mF128_605.F101_ID) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
     
'###################################  CALL SERVICE  ####################################'

   If Not CallService(gSASc, "E6_LstF101_Service", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            MsgBox pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
   
   ReDim pData(SERVICE_CONST_COL_COUNT - 1) As String

   'OUTPUT
   
   ReDim pSERVICE_DESCRIPTION(RowCount) As String
   ReDim pSERVICE_UNIT(RowCount) As String
   ReDim pSERVICE_QUANTITY(RowCount) As String
   ReDim pSERVICE_PRICE(RowCount) As String
   
   ROW_SERVICE = 0
   dblCOL_TOTAL_PRICE = 0
   For i = 0 To RowCount - 1
      'pData
      'pData(SERVICE_CONST_NO) = i + 1
      pData(SERVICE_CONST_NO) = gSASc.SASDGetValue(rcode, "F101_ORDER_N" & "[" & i & "]")
         
      pData(SERVICE_CONST_QUANTITY) = Format_Number(gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]"), 0, True)
      sQUANTITY = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
         
      pData(SERVICE_CONST_UNIT) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]")
      pData(SERVICE_CONST_DESCRIPTION) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]")
         
      pData(SERVICE_CONST_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]"), 2, True)
      sLast_price = gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]")
         
         
      sTEMP = Format_Number(CStr((CDbl(sQUANTITY) * CDbl(sLast_price))), 2, True)
      pData(SERVICE_CONST_TOTAL_PRICE) = Format_Number(sTEMP, 2, True)
      dblCOL_TOTAL_PRICE = dblCOL_TOTAL_PRICE + CDbl(sTEMP)
         
      pData(SERVICE_CONST_F128_ID) = gSASc.SASDGetValue(rcode, "F128_ID" & "[" & i & "]")
      pData(SERVICE_CONST_DOH_NO) = Format_MachineEx(gSASc.SASDGetValue(rcode, "DOH_NO" & "[" & i & "]"))  'DOH_NO
      pData(SERVICE_CONST_SERVICE_PRIVATE_ID) = gSASc.SASDGetValue(rcode, "SERVICE_PRIVATE_ID" & "[" & i & "]") 'SERVICE_PRIVA
      pData(SERVICE_CONST_SEQ_NO) = gSASc.SASDGetValue(rcode, "SEQ_NO" & "[" & i & "]")
         
      'pSERVICE
      pSERVICE_DESCRIPTION(i + 1) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]")
      pSERVICE_UNIT(i + 1) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]")
      pSERVICE_QUANTITY(i + 1) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
      pSERVICE_PRICE(i + 1) = gSASc.SASDGetValue(rcode, "PRICE" & "[" & i & "]")
         
      ROW_SERVICE = ROW_SERVICE + 1
         
      mCArray.Add pData
         
   Next i
   lngSERVICE_NUM_ROWS = ROW_SERVICE
   
   mF128_605.VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE[0]")
   mF128_605.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE[0]")
        
   If mF128_605.VAT_TYPE = "N" Then
      txtVAT_TYPE.Text = "ไม่อยู่ในระบบ VAT"
   ElseIf mF128_605.VAT_TYPE = "E" Then
      txtVAT_TYPE.Text = "ราคาไม่รวม VAT"
   Else
      txtVAT_TYPE.Text = "ราคารวม VAT"
   End If
   txtVAT.Text = mF128_605.VAT_RATE

   txtTOT_AMOUNT_COLUMN.Locked = False
   txtTOT_AMOUNT_COLUMN.Text = Format_Number(CStr(dblCOL_TOTAL_PRICE), 2, True)
   mF128_605.COL_TOTAL_PRICE = Trim$(txtTOT_AMOUNT_COLUMN.Text)
      
   If isRebind Then
      mCGridEx.Rebind
   End If
      
   Get_Data_F101_Service = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Data_F101_Service")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 

   frmEMSS627.Show vbModal, Me
   If frmEMSS627.Choose Then
      
      lost_focus_supplier = ""
      
      mF128_605.SUPPLIER_ID = frmEMSS627.gSUPPLIER_ID
      mF128_605.SUPPLIER_CODE = frmEMSS627.gSUPPLIER_CODE
      mF128_605.supplier_name = frmEMSS627.gSUPPLIER_NAME
      mF128_605.SUPPLIER_ADDRESS = frmEMSS627.gSUPPLIER_ADDRESS & CStr(IIf(frmEMSS627.gSUPPLIER_PROVINCE <> "", " " & frmEMSS627.gSUPPLIER_PROVINCE, ""))
      
      mF128_605.BOOK_NO = frmEMSS627.gBookNo
      mF128_605.BOOK_NAME = frmEMSS627.gBookName
      mF128_605.BANK_NAME = frmEMSS627.gBankName
            
      lost_focus_supplier = ""
      txtSUPPLIER_CODE.Text = mF128_605.SUPPLIER_CODE
      lost_focus_supplier = txtSUPPLIER_CODE.Text
      
      txtSUPPLIER_NAME.Text = mF128_605.supplier_name
      txtSUPPLIER_ADDRESS.Text = mF128_605.SUPPLIER_ADDRESS
      
      txtGFMIS_ACC_NO.Text = mF128_605.BOOK_NO
      txtGFMIS_ACC_NAME.Text = mF128_605.BOOK_NAME
      txtGFMIS_BANK_NAME.Text = mF128_605.BANK_NAME
      
      lost_focus_supplier = Trim$(txtSUPPLIER_CODE.Text)
         
'      If Trim$(txtSUPPLIER_CODE.Text) <> "" Then
'         Call Get_Supplier
'      End If
         
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS627)
   Set frmEMSS627 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSupplier_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Check_Offer_price() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Check_Offer_price = False
   
   If grdData.ItemCount > 0 Then
      For i = 1 To grdData.ItemCount
      
         If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
             If Format_Number(mCArray(i, CONST_PRICE), 2, True) = "0.00" Then
                MsgBox "ราคาจริง หน่วยละ ต้องมากกว่าศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
                grdData.row = i
                mLock.UnlockUI
                txtPRICE.SetFocus
                GoTo BEFORE_EXIT
             End If
         ElseIf gCurrReq_Type = gFlagForRepair.Private Then
             If Format_Number(mCArray(i, SERVICE_CONST_PRICE), 2, True) = "0.00" Then
                MsgBox "ราคาจริง หน่วยละ ต้องมากกว่าศูนย์", vbExclamation, MSG_TITLE_EXCLAMATION
                grdData.row = i
                mLock.UnlockUI
                txtPRICE.SetFocus
                GoTo BEFORE_EXIT
             End If
         End If
             
      Next i
   End If
   
   
Check_Offer_price = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Offer_price")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

'#################################### cmdSave ##########################################
Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   OLD_lCLICKED_TAB = lCLICKED_TAB
      
   Screen.MousePointer = vbHourglass
   
   If Not Check_Offer_price Then
      GoTo BEFORE_EXIT
   End If
   
   lost_focus_supplier = ""
   
   If MySaveClick Then
      Call LoadData
      Call Get_Vat
      Me.Enabled = True
      iMode = Ready
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
      If cmdSearchF101.Enabled Then cmdSearchF101.Enabled = False
      If cmdSearchF122.Enabled Then cmdSearchF122.Enabled = False
      mLock.UnlockUI
      txtF128_NO.SetFocus
      
      If lCLICKED_TAB = 0 Then
         SmartTab1.Selected(0) = True
      ElseIf lCLICKED_TAB = 1 Then
         SmartTab1.Selected(1) = True
      ElseIf lCLICKED_TAB = 2 Then
         SmartTab1.Selected(2) = True
      ElseIf lCLICKED_TAB = 3 Then
         SmartTab1.Selected(3) = True
      ElseIf lCLICKED_TAB = 4 Then
         SmartTab1.Selected(4) = True
      End If
      
      GoTo BEFORE_EXIT
      
   End If
   
   If OLD_lCLICKED_TAB = 0 Then
      SmartTab1.Selected(0) = True
   ElseIf OLD_lCLICKED_TAB = 1 Then
      SmartTab1.Selected(1) = True
   ElseIf OLD_lCLICKED_TAB = 2 Then
      SmartTab1.Selected(2) = True
   ElseIf OLD_lCLICKED_TAB = 3 Then
      SmartTab1.Selected(3) = True
   End If
   
BEFORE_EXIT:
   lost_focus_supplier = Trim$(txtSUPPLIER_CODE.Text)
   Screen.MousePointer = vbDefault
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
'#################################### MySave ##########################################'
Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle
Dim OLD_TAB As Long

   MySaveClick = False
   
   OLD_TAB = lCLICKED_TAB
   If Not ValidateData Then GoTo BEFORE_EXIT
   lCLICKED_TAB = OLD_TAB
        
   Select Case iMode
      Case Add
         If Not AddData Then
            GoTo BEFORE_EXIT
         Else

'            If grdData.Row = 1 Then
'               grdData.RowSelected(0) = True
'            End If
         End If
      Case edit
         If Not EditData Then
            GoTo BEFORE_EXIT
         Else

'            If grdData.Row = 1 Then
'               grdData.RowSelected(0) = True
'            End If
         End If
   End Select
   MySaveClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function


'#################################### AddData ##########################################'
Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim j As Long
Dim lRows As Long

Dim sF101_ID As String
Dim sF122_ID As String
Dim sSUPPLIER_ID As String
Dim sBudget_Type As String
Dim sF128_NO As String
Dim sF128_DATE As String
Dim sREQ_TYPE As String
Dim sProcure_method As String
Dim sAUTH_NAME As String
Dim sAUTH_POS As String

Dim sTOT_AMOUNT As String
Dim sCONSIGN_LOC As String
Dim sCONSIGN_PERIOD As String
Dim sCONSIGN_PERIOD_TYPE As String
Dim sFINE_PERCENT As String
Dim sFINE_PERDAY As String
Dim sDESC1 As String
Dim sDESC2 As String
Dim sREMARK1 As String
Dim sREMARK2 As String

Dim sREMARK3 As String
Dim sREMARK4 As String
Dim sREMARK5 As String
Dim sVAT_TYPE As String
Dim sVAT_RATE As String
Dim sREQ_STATUS As String
Dim sORG_ID As String
Dim sUSER_NAME As String

Dim sPART_ID As String
Dim sUNIT_ID As String
Dim sQUANTITY As String
Dim sPrice As String
Dim sREMARK As String

Dim sDOH_NO As String
Dim sSEQ_NO As String
Dim sSERVICE_PRIVATE_ID As String
Dim sDESCRIPTION As String
Dim sUNIT As String

Dim sF128_ORDER_N As String

Dim iRow As Long
Dim strTEMP As String
Dim strVAT_AMOUNT As String
Dim strTOT_AMOUNT_NOVAT As String

   AddData = False
   
   'Validate Before Add if It's Select from F122
   'If mF128_605.PROCURE_METHOD = "Q" Then
   If Len(mF128_605.F122_ID) > 0 Then
      iRow = grdData.ItemCount
         
         If iRow > 0 Then
            For i = 1 To iRow
               If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
                  If mCArray(i, CONST_PRICE) = "0.00" Or mCArray(i, CONST_PRICE) = "" Then
                     MsgBox "กรุณากรอก ราคาเสนอ หน่วยละ", vbExclamation, MSG_TITLE_EXCLAMATION
                     GoTo BEFORE_EXIT
                  End If
               Else
                  If mCArray(i, SERVICE_CONST_PRICE) = "0.00" Or mCArray(i, SERVICE_CONST_PRICE) = "" Then
                     MsgBox "กรุณากรอก ราคาเสนอ หน่วยละ", vbExclamation, MSG_TITLE_EXCLAMATION
                     GoTo BEFORE_EXIT
                  End If
               End If
            Next i
         End If
   End If
   'Validate Before Add if It's Select from F122
   
   

   sF101_ID = mF128_605.F101_ID
   sF122_ID = mF128_605.F122_ID
   sSUPPLIER_ID = mF128_605.SUPPLIER_ID
   sBudget_Type = gCurrBudgetEquipType
   sF128_NO = Trim$(txtF128_NO.Text)
   sF128_DATE = DateDMY2YMD(Trim$(mskF128_DATE.Text))
   sREQ_TYPE = gCurrReq_Type
   sProcure_method = mF128_605.PROCURE_METHOD
   sAUTH_NAME = Trim$(cboAUTH_NAME.Text)
   sAUTH_POS = Trim$(txtAUTH_POS.Text)
   '19/04/2548
   sCONSIGN_LOC = Trim$(txtCONSIGN_LOC.Text)
   sCONSIGN_PERIOD = Trim$(txtCONSIGN_PERIOD.Text)
   
   If cboCONSIGN_PERIOD_TYPE.listindex = 0 Then
      sCONSIGN_PERIOD_TYPE = "W"
   Else
      sCONSIGN_PERIOD_TYPE = "N"
   End If
   
   If CDbl(ChangeFormat(txtFINE_PERCENT1.Text)) < 1 Then
      txtFINE_PERCENT1.Text = CStr(CDbl(ChangeFormat(txtFINE_PERCENT1.Text)))
   End If
   
   If CDbl(ChangeFormat(txtFINE_PERCENT2.Text)) < 1 Then
      txtFINE_PERCENT2.Text = CStr(CDbl(ChangeFormat(txtFINE_PERCENT2.Text)))
   End If
   
'   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
'      sFINE_PERCENT = Trim$(txtFINE_PERCENT2.Text)
'      sFINE_PERDAY = Trim$(txtFINE_PERDAY.Text)
'   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
'      sFINE_PERCENT = Trim$(txtFINE_PERCENT1.Text)
'      sFINE_PERDAY = ""
'   End If
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      sFINE_PERCENT = Format_Number(Trim$(txtFINE_PERCENT1.Text), 2, False)
      sFINE_PERDAY = ""
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      sFINE_PERCENT = Format_Number(Trim$(txtFINE_PERCENT2.Text), 2, False)
      sFINE_PERDAY = Format_Number(Trim$(txtFINE_PERDAY.Text), 2, False)
   End If
   
   sDESC1 = Trim$(txtDESC1.Text)
   sDESC2 = Trim$(txtDESC2.Text)
   sREMARK1 = Trim$(txtREMARK1.Text)
   sREMARK2 = Trim$(txtREMARK2.Text)
   sREMARK3 = Trim$(txtREMARK3.Text)
   sREMARK4 = Trim$(txtREMARK4.Text)
   sREMARK5 = Trim$(txtREMARK5.Text)
   
   sVAT_TYPE = mF128_605.VAT_TYPE
   sVAT_RATE = mF128_605.VAT_RATE
   sREQ_STATUS = "Y" 'mF128_605.DOC_STATUS
   sORG_ID = gUser.Org_ID
   sUSER_NAME = gUser.UserName

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, pSASD, "F101_ID", sF101_ID) Then GoTo BEFORE_EXIT
   If sF122_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F122_ID", sF122_ID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_ID", sSUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F128_NO", sF128_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F128_DATE", sF128_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", sREQ_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PROCURE_METHOD", sProcure_method) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AUTH_NAME", sAUTH_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AUTH_POS", sAUTH_POS) Then GoTo BEFORE_EXIT
   
   If sCONSIGN_LOC <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONSIGN_LOC", sCONSIGN_LOC) Then GoTo BEFORE_EXIT
   End If
   If sCONSIGN_PERIOD <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONSIGN_PERIOD", sCONSIGN_PERIOD) Then GoTo BEFORE_EXIT
   End If
   If sCONSIGN_PERIOD_TYPE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONSIGN_PERIOD_TYPE", sCONSIGN_PERIOD_TYPE) Then GoTo BEFORE_EXIT
   End If
   If sFINE_PERCENT <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FINE_PERCENT", sFINE_PERCENT) Then GoTo BEFORE_EXIT
   End If
   If sFINE_PERDAY <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FINE_PERDAY", sFINE_PERDAY) Then GoTo BEFORE_EXIT
   End If
   If sDESC1 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC1", sDESC1) Then GoTo BEFORE_EXIT
   End If
   If sDESC2 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC2", sDESC2) Then GoTo BEFORE_EXIT
   End If
   If sREMARK1 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK1", sREMARK1) Then GoTo BEFORE_EXIT
   End If
   If sREMARK2 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK2", sREMARK2) Then GoTo BEFORE_EXIT
   End If
   
   If sREMARK3 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK3", sREMARK3) Then GoTo BEFORE_EXIT
   End If
   If sREMARK4 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK4", sREMARK4) Then GoTo BEFORE_EXIT
   End If
   
    If sREMARK5 <> "" Then If Not SASDAddVar(gSASc, pSASD, "REMARK5", sREMARK5) Then GoTo BEFORE_EXIT

   If sVAT_TYPE = "" Then
      Call Get_Vat
      sVAT_TYPE = mF128_605.VAT_TYPE
      sVAT_RATE = mF128_605.VAT_RATE
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "VAT_TYPE", sVAT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_RATE", sVAT_RATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", sREQ_STATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   
   '19/04/2548
   If Not SASDAddVar(gSASc, pSASD, "GFMIS_ACC_NO", txtGFMIS_ACC_NO.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "GFMIS_ACC_NAME", txtGFMIS_ACC_NAME.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "GFMIS_BANK_NAME", txtGFMIS_BANK_NAME.Text) Then GoTo BEFORE_EXIT
    
   If Not CalVatAmount(sTOT_AMOUNT, strTOT_AMOUNT_NOVAT, strVAT_AMOUNT) Then GoTo BEFORE_EXIT
   
'   strNOVAT = Format_Number((CDbl_EX(Trim$(SmartTextBox6.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
   
   If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(sTOT_AMOUNT, 2, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", Format_Number(strVAT_AMOUNT, 2, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strTOT_AMOUNT_NOVAT, 2, False)) Then GoTo BEFORE_EXIT
   
   '19/04/2548

   'INPUT RELATION
      'DETAIL
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         lRows = 0

          For i = 1 To lngDETAIL_NUM_ROWS
            sF128_ORDER_N = mCArray.data(grdData.RowIndex(i), CONST_NO)
            If Not SASDAddVar_Array(gSASc, pSASD, "F128_ORDER_N", sF128_ORDER_N, lRows) Then GoTo BEFORE_EXIT
            
            sPART_ID = Trim$(pDETAIL_PART_ID(i))
            If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", sPART_ID, lRows) Then GoTo BEFORE_EXIT
            
            sUNIT_ID = Trim$(pDETAIL_UNIT_ID(i))
            If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", sUNIT_ID, lRows) Then GoTo BEFORE_EXIT
            
            'sQUANTITY = Trim$(pDETAIL_QUANTITY(i))
            sQUANTITY = Format_Number(mCArray.data(grdData.RowIndex(i), CONST_QUANTITY), 0, False)
            If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lRows) Then GoTo BEFORE_EXIT
            
            'sprice = Trim$(pDETAIL_PRICE(i))
            sPrice = Format_Number(mCArray.data(grdData.RowIndex(i), CONST_PRICE), 2, False)
            If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", sPrice, lRows) Then GoTo BEFORE_EXIT
                        
            sREMARK = "REMARK"
            If Not SASDAddVar_Array(gSASc, pSASD, "REMARK", sREMARK, lRows) Then GoTo BEFORE_EXIT
            
            lRows = lRows + 1
         Next i

         If Not SASDAddVar(gSASc, pSASD, "ROWS_DETAIL", lRows) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "ROWS_INSERT", lRows) Then GoTo BEFORE_EXIT
      'SERVICE
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then 'P
         lRows = 0

          For i = 1 To lngSERVICE_NUM_ROWS
'            sDESCRIPTION = Trim$(pSERVICE_DESCRIPTION(i))
'            If Not SASDAddVar_Array(gSASc, pSASD, "DESCRIPTION", sDESCRIPTION, lRows) Then GoTo BEFORE_EXIT
'
'            sUNIT = Trim$(pSERVICE_UNIT(i))
'            If Not SASDAddVar_Array(gSASc, pSASD, "UNIT", sUNIT, lRows) Then GoTo BEFORE_EXIT
'
'            sQUANTITY = Trim$(pSERVICE_QUANTITY(i))
'            If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lRows) Then GoTo BEFORE_EXIT
'
'            sprice = Format_Number(Trim$(pSERVICE_PRICE(i)), 0, False)
'            If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", sprice, lRows) Then GoTo BEFORE_EXIT
            
            sF128_ORDER_N = mCArray.data(grdData.RowIndex(i), SERVICE_CONST_NO)
            If Not SASDAddVar_Array(gSASc, pSASD, "F128_ORDER_N", sF128_ORDER_N, lRows) Then GoTo BEFORE_EXIT
            
            sUNIT = mCArray.data(grdData.RowIndex(i), SERVICE_CONST_UNIT)
            If sUNIT <> "" Then
               If Not SASDAddVar_Array(gSASc, pSASD, "UNIT", sUNIT, lRows) Then GoTo BEFORE_EXIT
            End If
                        
            sQUANTITY = Format_Number(mCArray.data(grdData.RowIndex(i), SERVICE_CONST_QUANTITY), 0, False)
            If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lRows) Then GoTo BEFORE_EXIT
                        
            sPrice = Format_Number(mCArray.data(grdData.RowIndex(i), SERVICE_CONST_PRICE), 2, False)
            If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", sPrice, lRows) Then GoTo BEFORE_EXIT
                        
            sDESCRIPTION = mCArray.data(grdData.RowIndex(i), SERVICE_CONST_DESCRIPTION)
            If Not SASDAddVar_Array(gSASc, pSASD, "DESCRIPTION", sDESCRIPTION, lRows) Then GoTo BEFORE_EXIT
            
            sDOH_NO = mCArray.data(grdData.RowIndex(i), SERVICE_CONST_DOH_NO)
            If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO", sDOH_NO, lRows) Then GoTo BEFORE_EXIT
            
            sSERVICE_PRIVATE_ID = mCArray.data(grdData.RowIndex(i), SERVICE_CONST_SERVICE_PRIVATE_ID)
            If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_PRIVATE_ID", sSERVICE_PRIVATE_ID, lRows) Then GoTo BEFORE_EXIT
            
            sSEQ_NO = mCArray.data(grdData.RowIndex(i), SERVICE_CONST_SEQ_NO)
            If Not SASDAddVar_Array(gSASc, pSASD, "SEQ_NO", sSEQ_NO, lRows) Then GoTo BEFORE_EXIT
            
            lRows = lRows + 1
            
         Next i

         If Not SASDAddVar(gSASc, pSASD, "ROWS_SERVICE", lRows) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "ROWS_INSERT", lRows) Then GoTo BEFORE_EXIT
      End If


   'CALL SERVICE E6_InsF128
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_InsF128", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E6_InsF128" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_InsF128", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   mCArray.Clear

   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function
Private Function CalVatAmount(ByRef amount As String, amountNoVat As String, vatAmount As String) As Boolean
On Error GoTo ErrHandle
   CalVatAmount = False
       
   If mF128_605.VAT_TYPE = "V" Then
      amount = Replace(Trim$(txtTOT_AMOUNT_REAL.Text), ",", "")
      amountNoVat = val(amount) / (1 + val(txtVAT.Text) * 0.01)
      vatAmount = CStr(val(amount) - val(amountNoVat))
   ElseIf mF128_605.VAT_TYPE = "E" Then
      amountNoVat = Replace(Trim$(txtTOT_AMOUNT_COLUMN.Text), ",", "")
      vatAmount = amountNoVat * val(txtVAT.Text) * 0.01
      amount = val(amountNoVat) + val(vatAmount)
   ElseIf mF128_605.VAT_TYPE = "N" Then
      amount = Replace(Trim$(txtTOT_AMOUNT_REAL.Text), ",", "")
      amountNoVat = amount
      vatAmount = "0"
   End If
   
   CalVatAmount = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalVatAmount")
   Err.Raise gErrhandler.LastErrNo, "CalVatAmount", gErrhandler.LastErrMsg
End Function
'#################################### EditData ##########################################'
Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim j As Long
Dim lRows As Long

Dim sF101_ID As String
Dim sF122_ID As String
Dim sF128_ID As String
Dim sSUPPLIER_ID As String
Dim sBudget_Type As String
Dim sF128_NO As String
Dim sF128_DATE As String
Dim sREQ_TYPE As String
Dim sProcure_method As String
Dim sAUTH_NAME As String
Dim sAUTH_POS As String

Dim sTOT_AMOUNT As String
Dim sCONSIGN_LOC As String
Dim sCONSIGN_PERIOD As String
Dim sCONSIGN_PERIOD_TYPE As String
Dim sFINE_PERCENT As String
Dim sFINE_PERDAY As String
Dim sDESC1 As String
Dim sDESC2 As String
Dim sREMARK1 As String
Dim sREMARK2 As String

Dim sREMARK3 As String
Dim sREMARK4 As String
Dim sREMARK5 As String
Dim sVAT_TYPE As String
Dim sVAT_RATE As String
Dim sREQ_STATUS As String
Dim sORG_ID As String
Dim sUSER_NAME As String

Dim sPART_ID As String
Dim sUNIT_ID As String
Dim sQUANTITY As String
Dim sPrice As String
Dim sREMARK As String

Dim sSERVICE_PRIVATE_ID As String
Dim sDOH_NO As String
Dim sSEQ_NO As String
Dim sDESCRIPTION As String
Dim sUNIT As String

Dim sF128_ORDER_N As String

Dim iRow As Long
Dim strVAT_AMOUNT As String
Dim strTOT_AMOUNT_NOVAT As String

   EditData = False
   
   
   'Validate Before Add if It's Select from F122
   'If mF128_605.PROCURE_METHOD = "Q" Then
   If Len(mF128_605.F122_ID) > 0 Then
      iRow = grdData.ItemCount
         
         If iRow > 0 Then
            For i = 1 To iRow
               If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
                  If mCArray(i, CONST_PRICE) = "0.00" Or mCArray(i, CONST_PRICE) = "" Then
                     MsgBox "กรุณากรอก ราคาเสนอ หน่วยละ", vbExclamation, MSG_TITLE_EXCLAMATION
                     GoTo BEFORE_EXIT
                  End If
               Else
                  If mCArray(i, SERVICE_CONST_PRICE) = "0.00" Or mCArray(i, SERVICE_CONST_PRICE) = "" Then
                     MsgBox "กรุณากรอก ราคาเสนอ หน่วยละ", vbExclamation, MSG_TITLE_EXCLAMATION
                     GoTo BEFORE_EXIT
                  End If
               End If
            Next i
         End If
   End If
   'Validate Before Add if It's Select from F122
   
   

   sF128_ID = mF128_605.F128_ID
   sF101_ID = mF128_605.F101_ID
   sF128_NO = Trim$(txtF128_NO.Text)
   sF128_DATE = DateDMY2YMD(Trim$(mskF128_DATE.Text))
   sREQ_TYPE = gCurrReq_Type
   sAUTH_NAME = Trim$(cboAUTH_NAME.Text)
   sAUTH_POS = Trim$(txtAUTH_POS.Text)
   '19/04/2548
   sProcure_method = mF128_605.PROCURE_METHOD
   sCONSIGN_LOC = Trim$(txtCONSIGN_LOC.Text)
   sCONSIGN_PERIOD = Trim$(txtCONSIGN_PERIOD.Text)
   
   If cboCONSIGN_PERIOD_TYPE.listindex = 0 Then
      sCONSIGN_PERIOD_TYPE = "W"
   Else
      sCONSIGN_PERIOD_TYPE = "N"
   End If

'   If CDbl(txtFINE_PERCENT1.Text) < 1 Then
'      txtFINE_PERCENT1.Text = CStr(CDbl(txtFINE_PERCENT1.Text) * 100)
'   End If
'
'   If CDbl(txtFINE_PERCENT2.Text) < 1 Then
'      txtFINE_PERCENT2.Text = CStr(CDbl(txtFINE_PERCENT2.Text) * 100)
'   End If
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      sFINE_PERCENT = Format_Number(Trim$(txtFINE_PERCENT1.Text), 2, False)
      sFINE_PERDAY = ""
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      sFINE_PERCENT = Format_Number(Trim$(txtFINE_PERCENT2.Text), 2, False)
      sFINE_PERDAY = Format_Number(Trim$(txtFINE_PERDAY.Text), 2, False)
   End If
   
   sDESC1 = Trim$(txtDESC1.Text)
   sDESC2 = Trim$(txtDESC2.Text)
   sREMARK1 = Trim$(txtREMARK1.Text)
   sREMARK2 = Trim$(txtREMARK2.Text)
   sREMARK3 = Trim$(txtREMARK3.Text)
   sREMARK4 = Trim$(txtREMARK4.Text)
   sREMARK5 = Trim$(txtREMARK5.Text)
   sVAT_TYPE = mF128_605.VAT_TYPE
   sVAT_RATE = mF128_605.VAT_RATE
   sORG_ID = gUser.Org_ID
   sBudget_Type = gCurrBudgetEquipType
   sUSER_NAME = gUser.UserName

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, pSASD, "F128_ID", sF128_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_ID", sF101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F128_NO", sF128_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F128_DATE", sF128_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", sREQ_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AUTH_NAME", sAUTH_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AUTH_POS", sAUTH_POS) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "PROCURE_METHOD", sProcure_method) Then GoTo BEFORE_EXIT
   If sCONSIGN_LOC <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONSIGN_LOC", sCONSIGN_LOC) Then GoTo BEFORE_EXIT
   End If
   If sCONSIGN_PERIOD <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONSIGN_PERIOD", sCONSIGN_PERIOD) Then GoTo BEFORE_EXIT
   End If
   If sCONSIGN_PERIOD_TYPE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONSIGN_PERIOD_TYPE", sCONSIGN_PERIOD_TYPE) Then GoTo BEFORE_EXIT
   End If
   If sFINE_PERCENT <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FINE_PERCENT", sFINE_PERCENT) Then GoTo BEFORE_EXIT
   End If
   If sFINE_PERDAY <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FINE_PERDAY", sFINE_PERDAY) Then GoTo BEFORE_EXIT
   End If
   If sDESC1 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC1", sDESC1) Then GoTo BEFORE_EXIT
   End If
   If sDESC2 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC2", sDESC2) Then GoTo BEFORE_EXIT
   End If
   If sREMARK1 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK1", sREMARK1) Then GoTo BEFORE_EXIT
   End If
   If sREMARK2 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK2", sREMARK2) Then GoTo BEFORE_EXIT
   End If
   
   If sREMARK3 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK3", sREMARK3) Then GoTo BEFORE_EXIT
   End If
   If sREMARK4 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK4", sREMARK4) Then GoTo BEFORE_EXIT
   End If
   If sREMARK5 <> "" Then If Not SASDAddVar(gSASc, pSASD, "REMARK5", sREMARK5) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_TYPE", sVAT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_RATE", sVAT_RATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
        
   '19/04/2548
   If Not SASDAddVar(gSASc, pSASD, "GFMIS_ACC_NO", txtGFMIS_ACC_NO.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "GFMIS_ACC_NAME", Trim$(txtGFMIS_ACC_NAME.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "GFMIS_BANK_NAME", Trim$(txtGFMIS_BANK_NAME.Text)) Then GoTo BEFORE_EXIT
  
   If Not CalVatAmount(sTOT_AMOUNT, strTOT_AMOUNT_NOVAT, strVAT_AMOUNT) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(sTOT_AMOUNT, 2, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", Format_Number(strVAT_AMOUNT, 2, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strTOT_AMOUNT_NOVAT, 2, False)) Then GoTo BEFORE_EXIT
   '19/04/2548
        
'   If mF128_605.PROCURE_METHOD <> "Q" Then
'      If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_ID", mF128_605.SUPPLIER_ID) Then GoTo BEFORE_EXIT
'   End If
   If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_ID", mF128_605.SUPPLIER_ID) Then GoTo BEFORE_EXIT
   
      'INPUT RELATION
      
      'DETAIL
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         lRows = 0
         For i = 1 To grdData.ItemCount
            sF128_ORDER_N = Trim$(mCArray.data(i, CONST_NO))
            If Not SASDAddVar_Array(gSASc, pSASD, "F128_ORDER_N", sF128_ORDER_N, lRows) Then GoTo BEFORE_EXIT
            
            sPART_ID = Trim$(mCArray.data(i, CONST_PART_ID))
            If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", sPART_ID, lRows) Then GoTo BEFORE_EXIT
            
            sUNIT_ID = Trim$(mCArray.data(i, CONST_UNIT_ID))
            If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", sUNIT_ID, lRows) Then GoTo BEFORE_EXIT
            
            'sQUANTITY = Trim$(pDETAIL_QUANTITY(i))
            sQUANTITY = Format_Number(mCArray.data(grdData.RowIndex(i), CONST_QUANTITY), 0, False)
            If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lRows) Then GoTo BEFORE_EXIT
            
            'sprice = Trim$(pDETAIL_PRICE(i))
            sPrice = Format_Number(mCArray.data(grdData.RowIndex(i), CONST_PRICE), 2, False)
            If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", sPrice, lRows) Then GoTo BEFORE_EXIT
            
            sREMARK = Trim$(mCArray.data(i, CONST_REMARK))
            If Not SASDAddVar_Array(gSASc, pSASD, "REMARK", sREMARK, lRows) Then GoTo BEFORE_EXIT
            
            lRows = lRows + 1
         Next i
         If Not SASDAddVar(gSASc, pSASD, "ROWS_DETAIL", lRows) Then GoTo BEFORE_EXIT
      'SERVICE
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         lRows = 0
         For i = 1 To grdData.ItemCount
            sF128_ORDER_N = Trim$(mCArray.data(i, SERVICE_CONST_NO))
            If Not SASDAddVar_Array(gSASc, pSASD, "F128_ORDER_N", sF128_ORDER_N, lRows) Then GoTo BEFORE_EXIT
            
            sDOH_NO = mCArray.data(grdData.RowIndex(i), SERVICE_CONST_DOH_NO)
            If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO", sDOH_NO, lRows) Then GoTo BEFORE_EXIT
            
            sSERVICE_PRIVATE_ID = mCArray.data(grdData.RowIndex(i), SERVICE_CONST_SERVICE_PRIVATE_ID)
            If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_PRIVATE_ID", sSERVICE_PRIVATE_ID, lRows) Then GoTo BEFORE_EXIT
            
            sSEQ_NO = mCArray.data(grdData.RowIndex(i), SERVICE_CONST_SEQ_NO)
            If Not SASDAddVar_Array(gSASc, pSASD, "SEQ_NO", sSEQ_NO, lRows) Then GoTo BEFORE_EXIT
            
            sDESCRIPTION = Trim$(mCArray.data(i, SERVICE_CONST_DESCRIPTION))
            If Not SASDAddVar_Array(gSASc, pSASD, "DESCRIPTION", sDESCRIPTION, lRows) Then GoTo BEFORE_EXIT
            
            sUNIT = Trim$(mCArray.data(i, SERVICE_CONST_UNIT))
            If Not SASDAddVar_Array(gSASc, pSASD, "UNIT", sUNIT, lRows) Then GoTo BEFORE_EXIT
            
            'sQUANTITY = Trim$(mCArray.data(i, SERVICE_CONST_QUANTITY))
            sQUANTITY = Format_Number(Trim$(mCArray.data(i, SERVICE_CONST_QUANTITY)), 0, False)
            If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lRows) Then GoTo BEFORE_EXIT
            
            sPrice = Format_Number(Trim$(mCArray.data(i, SERVICE_CONST_PRICE)), 2, False)
            If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", sPrice, lRows) Then GoTo BEFORE_EXIT
            
            lRows = lRows + 1
         Next i
         If Not SASDAddVar(gSASc, pSASD, "ROWS_SERVICE", lRows) Then GoTo BEFORE_EXIT
      End If
      
   'CALL SERVICE
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_UpdF128", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_EDIT_FAIL, , "E6_UpdF128" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E6_UpdF128", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   'mCArray.Clear
   
   EditData = True
   
   Call LoadData
   grdData.row = 1
   Call grdData_RowColChange(1, 1)
   grdData.RowSelected(0) = True
   Call SelectData
   
  
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

'############################## Get_Data_F122_D #################################'
Private Function Get_Data_F122_D() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim sF122_ID As String
Dim sSUPPLIER_ID As String
Dim dblCOL_TOTAL_PRICE As Double
Dim sOFFER As String
Dim sNEGO As String
Dim sNEGO0 As String
Dim sNEGO1 As String
Dim sNEGO2 As String
Dim sQUANTITY As String
Dim sTEMP As String
Dim sCOL_TOTAL_PRICE As String

   Get_Data_F122_D = False
   sF122_ID = mF128_605.F122_ID
   sSERVICE_OPTION = "2"
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If sSERVICE_OPTION <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT
   End If
   
   If sF122_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F122_ID", sF122_ID) Then GoTo BEFORE_EXIT
   End If
   
   If sSUPPLIER_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_ID", sSUPPLIER_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, "E6_LstF122_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
     Select Case val(pCode)
        Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
           gDetail = pMsg
           Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
           GoTo BEFORE_EXIT
        Case RET_DUPLICATE_DATA ' 1003
           gDetail = pMsg
           Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
           GoTo BEFORE_EXIT
        Case RET_DATA_NOT_FOUND ' 1004
           gDetail = pMsg
           Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
           GoTo BEFORE_EXIT
        Case RET_INVALID_PRECONDITION ' 1005
           gDetail = pMsg
           MsgBox pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION
           GoTo BEFORE_EXIT
        Case RET_INVALID_DATABASE ' 1006
           gDetail = pMsg
           Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
           GoTo BEFORE_EXIT
        Case RET_OVER_MAX_LIMIT_ROW ' 1007
     End Select
   End If
   
   mCArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
   lngDETAIL_NUM_ROWS = RowCount
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   'OUTPUT
   ReDim pDETAIL_PART_ID(RowCount) As String
   ReDim pDETAIL_UNIT_ID(RowCount) As String
   ReDim pDETAIL_QUANTITY(RowCount) As String
   ReDim pDETAIL_PRICE(RowCount) As String
   
   ROW_DETAIL = 0
   dblCOL_TOTAL_PRICE = 0
   sCOL_TOTAL_PRICE = "0.00"
   '================================= Last Check
   For i = 0 To RowCount - 1
      pData(CONST_NO) = gSASc.SASDGetValue(rcode, "F122_ORDER_N" & "[" & i & "]")
      pData(CONST_QUANTITY) = Format_Number(gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]"), 0, True)
      sQUANTITY = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
      pData(CONST_UNIT_SHORT_NAME) = gSASc.SASDGetValue(rcode, "UNIT_SHORT_NAME" & "[" & i & "]")
      pData(CONST_MAKE_CODE) = gSASc.SASDGetValue(rcode, "MAKE_CODE" & "[" & i & "]")
      pData(CONST_PART_CODE) = gSASc.SASDGetValue(rcode, "PART_CODE" & "[" & i & "]")
      pData(CONST_PART_NAME) = gSASc.SASDGetValue(rcode, "PART_NAME" & "[" & i & "]")
     
      'pData(CONST_PRICE) = Format_Number(gSASc.SASDGetValue(rcode, "QUOTATION_PRICE" & "[" & i & "]"), 2, True)
      'sQuotation_price = gSASc.SASDGetValue(rcode, "QUOTATION_PRICE" & "[" & i & "]")
         
      '################################# OFFER_PRICE #####################################
      sTEMP = gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")
      If Trim$(sTEMP) = "" Then
         sOFFER = "0.00"
      Else
         sOFFER = Format_Number(Trim$(gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")), 2, True)
      End If
   
      '################################# NEGO_PRICE #####################################
      sNEGO0 = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
      sNEGO1 = gSASc.SASDGetValue(rcode, "NEGO_PRICE_1" & "[" & i & "]")
      sNEGO2 = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
      Call FindMin(sNEGO0, sNEGO1, sNEGO2, sTEMP)
   
      sNEGO = Format_Number(Trim$(sTEMP), 2, True)
   
      'If CDbl(sNEGO) < CDbl(sOFFER) Then
      If sNEGO <> "0.00" Then
         sTEMP = sNEGO
         pData(CONST_PRICE) = Format_Number(Trim$(sTEMP), 2, True)
         dblCOL_TOTAL_PRICE = 0
         dblCOL_TOTAL_PRICE = CLng(sQUANTITY) * CDbl(sTEMP)
         pData(CONST_TOTAL_PRICE) = Format_Number(CStr(CLng(sQUANTITY) * CDbl(sTEMP)), 2, True)
      Else
         sTEMP = sOFFER
         pData(CONST_PRICE) = Format_Number(Trim$(sTEMP), 2, True)
         dblCOL_TOTAL_PRICE = 0
         dblCOL_TOTAL_PRICE = CLng(sQUANTITY) * CDbl(sTEMP)
         pData(CONST_TOTAL_PRICE) = Format_Number(CStr(dblCOL_TOTAL_PRICE), 2, True)
      End If
   
      'FIND TOTAL_PRICE
      sCOL_TOTAL_PRICE = CStr(CDbl(sCOL_TOTAL_PRICE) + dblCOL_TOTAL_PRICE)
     
      lost_focus_supplier = ""
      mF128_605.SUPPLIER_ID = gSASc.SASDGetValue(rcode, "SUPPLIER_ID" & "[" & i & "]")
      mF128_605.SUPPLIER_CODE = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
      mF128_605.SUPPLIER_ADDRESS = gSASc.SASDGetValue(rcode, "SUPPLIER_ADDRESS" & "[" & i & "]")
     
      lost_focus_supplier = ""
      txtSUPPLIER_CODE.Text = Trim$(mF128_605.SUPPLIER_CODE)
      txtSUPPLIER_ADDRESS.Text = Trim$(mF128_605.SUPPLIER_ADDRESS)
      lost_focus_supplier = txtSUPPLIER_CODE.Text
     
      mF128_605.supplier_name = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
      txtSUPPLIER_NAME.Text = Trim$(mF128_605.supplier_name)
   
      mF128_605.VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE" & "[" & i & "]")
      mF128_605.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE" & "[" & i & "]")
      mF128_605.MAKE_ID = gSASc.SASDGetValue(rcode, "MAKE_ID" & "[" & i & "]")

      pData(CONST_PART_ID) = gSASc.SASDGetValue(rcode, "PART_ID" & "[" & i & "]")
      pData(CONST_MAKE_ID) = gSASc.SASDGetValue(rcode, "MAKE_ID" & "[" & i & "]")
      pData(CONST_MAKE_CODE) = gSASc.SASDGetValue(rcode, "MAKE_CODE" & "[" & i & "]")
      pData(CONST_MAKE_NAME) = gSASc.SASDGetValue(rcode, "MAKE_NAME" & "[" & i & "]")
      pData(CONST_UNIT_ID) = gSASc.SASDGetValue(rcode, "UNIT_ID" & "[" & i & "]")
      pData(CONST_UNIT_CODE) = gSASc.SASDGetValue(rcode, "UNIT_CODE" & "[" & i & "]")
      
      'pDETAIL
      pDETAIL_PART_ID(i + 1) = gSASc.SASDGetValue(rcode, "PART_ID" & "[" & i & "]")
      pDETAIL_UNIT_ID(i + 1) = gSASc.SASDGetValue(rcode, "UNIT_ID" & "[" & i & "]")
      pDETAIL_QUANTITY(i + 1) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
      'pDETAIL_PRICE(i + 1) = gSASc.SASDGetValue(rcode, "QUOTATION_PRICE" & "[" & i & "]")
      pDETAIL_PRICE(i + 1) = pData(CONST_PRICE)
      ROW_DETAIL = ROW_DETAIL + 1
      
      mF128_605.VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE" & "[" & i & "]")
      mF128_605.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE" & "[" & i & "]")
     
     mCArray.Add pData

   Next i

   lngDETAIL_NUM_ROWS = ROW_DETAIL
   txtTOT_AMOUNT_REAL.Locked = False
   txtTOT_AMOUNT_COLUMN.Locked = False
      
   'mF128_605.VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE")
   'mF128_605.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE")
   
   If mF128_605.VAT_TYPE = "N" Then
      txtVAT_TYPE.Text = "ไม่อยู่ในระบบ VAT"
   ElseIf mF128_605.VAT_TYPE = "E" Then
      txtVAT_TYPE.Text = "ราคาไม่รวม VAT"
   Else
      txtVAT_TYPE.Text = "ราคารวม VAT"
   End If
   txtVAT.Text = mF128_605.VAT_RATE
   
   txtTOT_AMOUNT_COLUMN.Text = Format_Number(sCOL_TOTAL_PRICE, 2, True)
   mF128_605.COL_TOTAL_PRICE = sCOL_TOTAL_PRICE
   
   mCGridEx.Rebind
      
   Get_Data_F122_D = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Data_F122_D")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
'############################## Get_Data_F122_Service #################################'
Private Function Get_Data_F122_Service() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim sF122_ID As String
Dim sSUPPLIER_ID As String
Dim dblCOL_TOTAL_PRICE As Double
Dim sOFFER As String
Dim sNEGO As String
Dim sNEGO0 As String
Dim sNEGO1 As String
Dim sNEGO2 As String
Dim sQUANTITY As String
Dim sTEMP As String
Dim sCOL_TOTAL_PRICE As String
   Get_Data_F122_Service = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If mF128_605.F122_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F122_ID", mF128_605.F122_ID) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
      
'###################################  CALL SERVICE  ####################################'
      
   If Not CallService(gSASc, "E6_LstF122_Service", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            MsgBox pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
   lngDETAIL_NUM_ROWS = RowCount
   
   ReDim pData(SERVICE_CONST_COL_COUNT - 1) As String
   
   'OUTPUT
   ReDim pSERVICE_DESCRIPTION(RowCount) As String
   ReDim pSERVICE_UNIT(RowCount) As String
   ReDim pSERVICE_QUANTITY(RowCount) As String
   ReDim pSERVICE_PRICE(RowCount) As String
   
   ROW_SERVICE = 0
   dblCOL_TOTAL_PRICE = 0
   
   mCArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
         
   dblCOL_TOTAL_PRICE = 0
   sCOL_TOTAL_PRICE = "0.00"
   For i = 0 To RowCount - 1
      'pData(SERVICE_CONST_NO) = i + 1
      pData(SERVICE_CONST_NO) = gSASc.SASDGetValue(rcode, "F122_ORDER_N" & "[" & i & "]")
      pData(SERVICE_CONST_QUANTITY) = Format_Number(gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]"), 0, True)
      sQUANTITY = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
                              
      '################################# OFFER_PRICE #####################################
      sTEMP = gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")
      If Trim$(sTEMP) = "" Then
         sOFFER = "0.00"
      Else
         sOFFER = Format_Number(Trim$(gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")), 2, True)
      End If

      '################################# NEGO_PRICE #####################################
      sNEGO0 = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
      sNEGO1 = gSASc.SASDGetValue(rcode, "NEGO_PRICE_1" & "[" & i & "]")
      sNEGO2 = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
      Call FindMin(sNEGO0, sNEGO1, sNEGO2, sTEMP)

      sNEGO = Format_Number(Trim$(sTEMP), 2, True)

      If sNEGO <> "0.00" Then
         sTEMP = sNEGO
         pData(SERVICE_CONST_PRICE) = Format_Number(Trim$(sTEMP), 2, True)
         dblCOL_TOTAL_PRICE = 0
         dblCOL_TOTAL_PRICE = CLng(sQUANTITY) * CDbl(sTEMP)
         pData(SERVICE_CONST_TOTAL_PRICE) = Format_Number(CStr(CLng(sQUANTITY) * CDbl(sTEMP)), 2, True)
      Else
         sTEMP = sOFFER
         pData(SERVICE_CONST_PRICE) = Format_Number(Trim$(sTEMP), 2, True)
         dblCOL_TOTAL_PRICE = 0
         dblCOL_TOTAL_PRICE = CLng(sQUANTITY) * CDbl(sTEMP)
         pData(SERVICE_CONST_TOTAL_PRICE) = Format_Number(CStr(dblCOL_TOTAL_PRICE), 2, True)
      End If

      'FIND TOTAL_PRICE
      sCOL_TOTAL_PRICE = CStr(CDbl(sCOL_TOTAL_PRICE) + dblCOL_TOTAL_PRICE)
      
      pData(SERVICE_CONST_UNIT) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]")
      pData(SERVICE_CONST_DOH_NO) = Format_MachineEx(gSASc.SASDGetValue(rcode, "DOH_NO" & "[" & i & "]"))  'DOH_NO
      pData(SERVICE_CONST_DESCRIPTION) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]")
      pData(SERVICE_CONST_SERVICE_PRIVATE_ID) = gSASc.SASDGetValue(rcode, "SERVICE_PRIVATE_ID" & "[" & i & "]") 'SERVICE_PRIVA
      pData(SERVICE_CONST_SEQ_NO) = gSASc.SASDGetValue(rcode, "SEQ_NO" & "[" & i & "]")
      
      mCArray.Add pData

   Next i
   
   mF128_605.VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE[0]")
   mF128_605.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE[0]")
  
  If mF128_605.VAT_TYPE = "N" Then
     txtVAT_TYPE.Text = "ไม่อยู่ในระบบ VAT"
  ElseIf mF128_605.VAT_TYPE = "E" Then
     txtVAT_TYPE.Text = "ราคาไม่รวม VAT"
  Else
     txtVAT_TYPE.Text = "ราคารวม VAT"
  End If
  txtVAT.Text = mF128_605.VAT_RATE
   
   txtTOT_AMOUNT_COLUMN.Locked = False
   txtTOT_AMOUNT_COLUMN.Text = Format_Number(sCOL_TOTAL_PRICE, 2, True)
   mF128_605.COL_TOTAL_PRICE = sCOL_TOTAL_PRICE
   
   mCGridEx.Rebind
   
   'OLD
   ROW_SERVICE = 0
   For i = 0 To RowCount - 1
      
      mF128_605.SUPPLIER_ID = gSASc.SASDGetValue(rcode, "SUPPLIER_ID" & "[" & i & "]")
      mF128_605.SUPPLIER_CODE = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
      mF128_605.supplier_name = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
      
      pSERVICE_DESCRIPTION(i + 1) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]")
      pSERVICE_UNIT(i + 1) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]")
      pSERVICE_QUANTITY(i + 1) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
      ROW_SERVICE = ROW_SERVICE + 1
   Next i
   
   lost_focus_supplier = ""
   txtSUPPLIER_CODE.Text = Trim$(mF128_605.SUPPLIER_CODE)
   txtSUPPLIER_NAME.Text = Trim$(mF128_605.supplier_name)
   Call Get_Supplier

   lngSERVICE_NUM_ROWS = ROW_SERVICE
      
   Get_Data_F122_Service = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Data_F122_Service")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Sub FindMin(ByRef str1 As String, ByRef str2 As String, ByRef str3 As String, ByRef sAnswer As String)
On Error GoTo ErrHandle


      If ((str1 = "") Or (str1 = "0")) Then
         str1 = "0.00"
      End If
      If ((str2 = "") Or (str2 = "0")) Then
         str2 = "0.00"
      End If
      If ((str3 = "") Or (str3 = "0")) Then
         str3 = "0.00"
      End If
      
      If str3 <> "0.00" Then
         sAnswer = str3
         GoTo BEFORE_EXIT
      ElseIf str2 <> "0.00" Then
         sAnswer = str2
         GoTo BEFORE_EXIT
      Else
         sAnswer = str1
         GoTo BEFORE_EXIT
      End If
                
      

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindMin")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Get_F122() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim sBudget_Type As String
Dim sORG_ID As String
Dim sCode As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim strTEMP As String

   Get_F122 = False
   
   mCArray.Clear
   mCGridEx.Rebind
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   sBudget_Type = gCurrBudgetEquipType
   sORG_ID = gUser.Org_ID
   
   If mF128_605.F122_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F122_NO", mF128_605.F122_NO) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   If sBudget_Type <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   End If
   
   If sORG_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_GetF122", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetF122" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetF122", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            MsgBox pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   'OUTPUT
   mF128_605.F122_ID = gSASc.SASDGetValue(rcode, "F122_ID")
   mF128_605.F101_ID = gSASc.SASDGetValue(rcode, "F101_ID")
   txtRef.Text = mF128_605.F101_ID
   mF128_605.F122_NO = gSASc.SASDGetValue(rcode, "F122_NO")
   mF128_605.F101_NO = gSASc.SASDGetValue(rcode, "F101_NO")
   txtRef.Text = gSASc.SASDGetValue(rcode, "F101_NO")

   mF128_605.SUPPLIER_ID = gSASc.SASDGetValue(rcode, "SUPPLIER_ID[0]")
   mF128_605.SUPPLIER_CODE = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE[0]")
   txtSUPPLIER_CODE.Text = mF128_605.SUPPLIER_CODE
   mF128_605.supplier_name = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME[0]")
   txtSUPPLIER_NAME.Text = mF128_605.supplier_name
   
   'Call Get_Supplier
   
   Get_F122 = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_F122")
   Err.Raise gErrhandler.LastErrNo, "Get_F122", gErrhandler.LastErrMsg
End Function
Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim sRow As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   sRow = grdData.row
   If Not MyDeleteClick Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = Initial
   Call SetButton(iMode)
   Call SetMode(Me, iMode)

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
Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String

   MyDeleteClick = False
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearAll
   mCArray.Clear
   mCGridEx.Rebind
   
   MyDeleteClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sF128_ID As String
Dim sF101_ID As String
Dim sORG_ID As String
Dim sBudget_Type As String
Dim sUSER_NAME As String
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
   DeleteData = False

   sF128_ID = mF128_605.F128_ID
   If Trim$(sF128_ID) = "" Then
      ''Call MsgBox(GetMsg(Missing_Data, Label1.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   sF101_ID = mF128_605.F101_ID
   If Trim$(sF101_ID) = "" Then
      ''Call MsgBox(GetMsg(Missing_Data, Label6.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   sORG_ID = gUser.Org_ID
   sBudget_Type = gCurrBudgetEquipType
   sUSER_NAME = gUser.UserName

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F128_ID", sF128_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_ID", sF101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_DelF128", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E6_DelF128" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_DelF128", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   mCArray.Clear
   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
Private Sub ClearAll()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       If (TypeOf obj Is ComboBox) Then
           obj.listindex = 0
       End If
       If (TypeOf obj Is OptionButton) Then
           obj.value = 0
       End If
       If (TypeOf obj Is ComboSelect) Then
           obj.TextClear
           obj.listindex = -1
       End If
   Next obj
   mskF128_DATE.Text = gConstMskDate
   
   Call PreCondition
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearAll_Except(TEMP_TEXT As String)
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
       
       If (TypeOf obj Is SmartTextBox) And obj.Name <> TEMP_TEXT Then
           obj.Text = ""
       End If
       If (TypeOf obj Is ComboBox) Then
           obj.listindex = 0
       End If
       If (TypeOf obj Is OptionButton) Then
           obj.value = 0
       End If
      If (TypeOf obj Is ComboSelect) Then
           obj.TextClear
           obj.listindex = -1
      End If
   Next obj
   mskF128_DATE.Text = gConstMskDate
   
   Call PreCondition
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll_Except")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub Clear_mF128_605()
On Error GoTo ErrHandle

   mF128_605.F128_ID = ""
   mF128_605.F122_ID = ""
   mF128_605.F122_NO = ""
   mF128_605.F101_ID = ""
   mF128_605.F101_NO = ""
   mF128_605.Org_ID = ""
   mF128_605.Org_Code = ""
   mF128_605.Org_Name = ""
   mF128_605.BUDGET_TYPE = ""
   mF128_605.SUPPLIER_ID = ""
   mF128_605.SUPPLIER_CODE = ""
   mF128_605.supplier_name = ""
   mF128_605.SUPPLIER_ADDRESS = ""
   mF128_605.f128_no = ""
   mF128_605.f128_date = gConstMskDate '__/__/____
   mF128_605.Req_Type = ""
   mF128_605.PROCURE_METHOD = ""
   mF128_605.AUTH_NAME = ""
   mF128_605.AUTH_POS = ""
   mF128_605.TOT_AMOUNT = ""
   mF128_605.CONSIGN_LOC = ""
   mF128_605.CONSIGN_PERIOD = ""
   mF128_605.CONSIGN_PERIOD_TYPE = ""
   mF128_605.FINE_PERCENT = ""
   mF128_605.FINE_PERDAY = ""
   mF128_605.DESC1 = ""
   mF128_605.DESC2 = ""
   mF128_605.REMARK1 = ""
   mF128_605.REMARK2 = ""
   mF128_605.REMARK3 = ""
   mF128_605.REMARK4 = ""
   mF128_605.DOC_STATUS = ""
   mF128_605.VAT_TYPE = ""
   mF128_605.VAT_RATE = ""
   mF128_605.CREATE_USER = ""
   mF128_605.CREATE_DATETIME = ""
   mF128_605.UPDATE_USER = ""
   mF128_605.UPDATE_DATETIME = ""
   mF128_605.UPDATEPRICE_USER = ""
   mF128_605.UPDATEPRICE_DATETIME = ""
   mF128_605.PART_ID = ""
   mF128_605.PART_CODE = ""
   mF128_605.PART_NAME = ""
   mF128_605.MAKE_ID = ""
   mF128_605.make_code = ""
   mF128_605.MAKE_NAME = ""
   mF128_605.UNIT_ID = ""
   mF128_605.UNIT_CODE = ""
   mF128_605.UNIT_SHORT_NAME = ""
   mF128_605.QUANTITY = ""
   mF128_605.PRICE = ""
   mF128_605.REMARK = ""
   mF128_605.TOTAL_PRICE = ""
   mF128_605.COL_TOTAL_PRICE = ""
   '19/04/2548
   mF128_605.VAT_AMOUNT = ""
   mF128_605.TOT_AMOUNT_NOVAT = ""
   '19/04/2548

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_mF128_605")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld_mF128_605()
On Error GoTo ErrHandle

   OldmF128_605.F128_ID = mF128_605.F128_ID
   OldmF128_605.F122_ID = mF128_605.F122_ID
   OldmF128_605.F122_NO = mF128_605.F122_NO
   OldmF128_605.F101_ID = mF128_605.F101_ID
   OldmF128_605.F101_NO = mF128_605.F101_NO
   OldmF128_605.Org_ID = mF128_605.Org_ID
   OldmF128_605.Org_Code = mF128_605.Org_Code
   OldmF128_605.Org_Name = mF128_605.Org_Name
   OldmF128_605.BUDGET_TYPE = mF128_605.BUDGET_TYPE
   OldmF128_605.SUPPLIER_ID = mF128_605.SUPPLIER_ID
   OldmF128_605.SUPPLIER_CODE = mF128_605.SUPPLIER_CODE
   OldmF128_605.supplier_name = mF128_605.supplier_name
   OldmF128_605.SUPPLIER_ADDRESS = mF128_605.SUPPLIER_ADDRESS
   OldmF128_605.f128_no = mF128_605.f128_no
   OldmF128_605.f128_date = mF128_605.f128_date
   OldmF128_605.Req_Type = mF128_605.Req_Type
   OldmF128_605.PROCURE_METHOD = mF128_605.PROCURE_METHOD
   OldmF128_605.AUTH_NAME = mF128_605.AUTH_NAME
   OldmF128_605.AUTH_POS = mF128_605.AUTH_POS
   OldmF128_605.TOT_AMOUNT = mF128_605.TOT_AMOUNT
   OldmF128_605.CONSIGN_LOC = mF128_605.CONSIGN_LOC
   OldmF128_605.CONSIGN_PERIOD = mF128_605.CONSIGN_PERIOD
   OldmF128_605.CONSIGN_PERIOD_TYPE = mF128_605.CONSIGN_PERIOD_TYPE
   OldmF128_605.FINE_PERCENT = mF128_605.FINE_PERCENT
   OldmF128_605.FINE_PERDAY = mF128_605.FINE_PERDAY
   OldmF128_605.DESC1 = mF128_605.DESC1
   OldmF128_605.DESC2 = mF128_605.DESC2
   OldmF128_605.REMARK1 = mF128_605.REMARK1
   OldmF128_605.REMARK2 = mF128_605.REMARK2
   OldmF128_605.REMARK3 = mF128_605.REMARK3
   OldmF128_605.REMARK4 = mF128_605.REMARK4
   OldmF128_605.DOC_STATUS = mF128_605.DOC_STATUS
   OldmF128_605.VAT_TYPE = mF128_605.VAT_TYPE
   OldmF128_605.VAT_RATE = mF128_605.VAT_RATE
   OldmF128_605.CREATE_USER = mF128_605.CREATE_USER
   OldmF128_605.CREATE_DATETIME = mF128_605.CREATE_DATETIME
   OldmF128_605.UPDATE_USER = mF128_605.UPDATE_USER
   OldmF128_605.UPDATE_DATETIME = mF128_605.UPDATE_DATETIME
   OldmF128_605.UPDATEPRICE_USER = mF128_605.UPDATEPRICE_USER
   OldmF128_605.UPDATEPRICE_DATETIME = mF128_605.UPDATEPRICE_DATETIME
   OldmF128_605.PART_ID = mF128_605.PART_ID
   OldmF128_605.PART_CODE = mF128_605.PART_CODE
   OldmF128_605.PART_NAME = mF128_605.PART_NAME
   OldmF128_605.MAKE_ID = mF128_605.MAKE_ID
   OldmF128_605.make_code = mF128_605.make_code
   OldmF128_605.MAKE_NAME = mF128_605.MAKE_NAME
   OldmF128_605.UNIT_ID = mF128_605.UNIT_ID
   OldmF128_605.UNIT_CODE = mF128_605.UNIT_CODE
   OldmF128_605.UNIT_SHORT_NAME = mF128_605.UNIT_SHORT_NAME
   OldmF128_605.QUANTITY = mF128_605.QUANTITY
   OldmF128_605.PRICE = mF128_605.PRICE
   OldmF128_605.REMARK = mF128_605.REMARK
   OldmF128_605.TOTAL_PRICE = mF128_605.TOTAL_PRICE
   OldmF128_605.COL_TOTAL_PRICE = mF128_605.COL_TOTAL_PRICE
   OldmF128_605.unit = mF128_605.unit
   OldmF128_605.Description = mF128_605.Description

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld_mF128_605")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetOld_mF128_605()
On Error GoTo ErrHandle

   mF128_605.F128_ID = OldmF128_605.F128_ID
   mF128_605.F122_ID = OldmF128_605.F122_ID
   mF128_605.F122_NO = OldmF128_605.F122_NO
   mF128_605.F101_ID = OldmF128_605.F101_ID
   mF128_605.F101_NO = OldmF128_605.F101_NO
   mF128_605.Org_ID = OldmF128_605.Org_ID
   mF128_605.Org_Code = OldmF128_605.Org_Code
   mF128_605.Org_Name = OldmF128_605.Org_Name
   mF128_605.BUDGET_TYPE = OldmF128_605.BUDGET_TYPE
   mF128_605.SUPPLIER_ID = OldmF128_605.SUPPLIER_ID
   mF128_605.SUPPLIER_CODE = OldmF128_605.SUPPLIER_CODE
   mF128_605.supplier_name = OldmF128_605.supplier_name
   mF128_605.SUPPLIER_ADDRESS = OldmF128_605.SUPPLIER_ADDRESS
   mF128_605.f128_no = OldmF128_605.f128_no
   mF128_605.f128_date = OldmF128_605.f128_date
   mF128_605.Req_Type = OldmF128_605.Req_Type
   mF128_605.PROCURE_METHOD = OldmF128_605.PROCURE_METHOD
   mF128_605.AUTH_NAME = OldmF128_605.AUTH_NAME
   mF128_605.AUTH_POS = OldmF128_605.AUTH_POS
   mF128_605.TOT_AMOUNT = OldmF128_605.TOT_AMOUNT
   mF128_605.CONSIGN_LOC = OldmF128_605.CONSIGN_LOC
   mF128_605.CONSIGN_PERIOD = OldmF128_605.CONSIGN_PERIOD
   mF128_605.CONSIGN_PERIOD_TYPE = OldmF128_605.CONSIGN_PERIOD_TYPE
   mF128_605.FINE_PERCENT = OldmF128_605.FINE_PERCENT
   mF128_605.FINE_PERDAY = OldmF128_605.FINE_PERDAY
   mF128_605.DESC1 = OldmF128_605.DESC1
   mF128_605.DESC2 = OldmF128_605.DESC2
   mF128_605.REMARK1 = OldmF128_605.REMARK1
   mF128_605.REMARK2 = OldmF128_605.REMARK2
   mF128_605.REMARK3 = OldmF128_605.REMARK3
   mF128_605.REMARK4 = OldmF128_605.REMARK4
   mF128_605.DOC_STATUS = OldmF128_605.DOC_STATUS
   mF128_605.VAT_TYPE = OldmF128_605.VAT_TYPE
   mF128_605.VAT_RATE = OldmF128_605.VAT_RATE
   mF128_605.CREATE_USER = OldmF128_605.CREATE_USER
   mF128_605.CREATE_DATETIME = OldmF128_605.CREATE_DATETIME
   mF128_605.UPDATE_USER = OldmF128_605.UPDATE_USER
   mF128_605.UPDATE_DATETIME = OldmF128_605.UPDATE_DATETIME
   mF128_605.UPDATEPRICE_USER = OldmF128_605.UPDATEPRICE_USER
   mF128_605.UPDATEPRICE_DATETIME = OldmF128_605.UPDATEPRICE_DATETIME
   mF128_605.PART_ID = OldmF128_605.PART_ID
   mF128_605.PART_CODE = OldmF128_605.PART_CODE
   mF128_605.PART_NAME = OldmF128_605.PART_NAME
   mF128_605.MAKE_ID = OldmF128_605.MAKE_ID
   mF128_605.make_code = OldmF128_605.make_code
   mF128_605.MAKE_NAME = OldmF128_605.MAKE_NAME
   mF128_605.UNIT_ID = OldmF128_605.UNIT_ID
   mF128_605.UNIT_CODE = OldmF128_605.UNIT_CODE
   mF128_605.UNIT_SHORT_NAME = OldmF128_605.UNIT_SHORT_NAME
   mF128_605.QUANTITY = OldmF128_605.QUANTITY
   mF128_605.PRICE = OldmF128_605.PRICE
   mF128_605.REMARK = OldmF128_605.REMARK
   mF128_605.TOTAL_PRICE = OldmF128_605.TOTAL_PRICE
   mF128_605.COL_TOTAL_PRICE = OldmF128_605.COL_TOTAL_PRICE
   mF128_605.unit = OldmF128_605.unit
   mF128_605.Description = OldmF128_605.Description

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld_mF128_605")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld()
On Error GoTo ErrHandle
   OldcboCONSIGN_PERIOD_TYPE = cboCONSIGN_PERIOD_TYPE.Text
   OldcboAUTH_NAME = cboAUTH_NAME.Text
   OldtxtAUTH_POS = txtAUTH_POS.Text
   OldtxtTOT_AMOUNT_REAL = txtTOT_AMOUNT_REAL.Text
   OldtxtCONSIGN_LOC = txtCONSIGN_LOC.Text
   OldtxtCONSIGN_PERIOD = txtCONSIGN_PERIOD.Text
   OldtxtCreateDate = txtCreateDate.Text
   OldtxtCreateUser = txtCreateUser.Text
   Oldtxtdesc1 = txtDESC1.Text
   OldtxtDESC2 = txtDESC2.Text
   OldtxtF128_NO = txtF128_NO.Text
   OldtxtFINE_PERCENT1 = txtFINE_PERCENT1.Text
   OldtxtFINE_PERCENT2 = txtFINE_PERCENT2.Text
   OldtxtFINE_PERDAY = txtFINE_PERDAY.Text
   oldtxtMakeCode = txtMakeCode.Text
   oldtxtMakeName = txtMakeName.Text
   OldtxtPARTCODE = txtPartCode.Text
   OldtxtPARTNAME = txtPartName.Text
   OldtxtPRICE = txtPRICE.Text
   OldtxtQUANTITY = txtQUANTITY.Text
   OldtxtRef = txtRef.Text
   OldtxtREMARK1 = txtREMARK1.Text
   OldtxtREMARK2 = txtREMARK2.Text
   OldtxtREMARK3 = txtREMARK3.Text
   OldtxtREMARK4 = txtREMARK4.Text
   OldtxtREMARK5 = txtREMARK5.Text
   OldtxtSUPPLIER_ADDRESS = txtSUPPLIER_ADDRESS.Text
   OldtxtSUPPLIER_CODE = txtSUPPLIER_CODE.Text
   OldtxtSUPPLIER_NAME = txtSUPPLIER_NAME.Text
   OldtxtTOTAL_PRICE = txtTOTAL_PRICE.Text
   OldtxtUpdateDate = txtUpdateDate.Text
   OldtxtUpdateUser = txtUpdateUser.Text
   OldmskF128_DATE = mskF128_DATE.Text
   
   OldtxtGFMIS_ACC_NO = txtGFMIS_ACC_NO.Text
   OldtxtGFMIS_ACC_NAME = txtGFMIS_ACC_NAME.Text
   OldtxtGFMIS_BANK_NAME = txtGFMIS_BANK_NAME.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetOld()
On Error GoTo ErrHandle
   
   cboAUTH_NAME.TextStamp (OldcboAUTH_NAME)
   cboCONSIGN_PERIOD_TYPE.Text = OldcboCONSIGN_PERIOD_TYPE
   txtAUTH_POS.Text = OldtxtAUTH_POS
   txtTOT_AMOUNT_REAL.Text = OldtxtTOT_AMOUNT_REAL
   txtCONSIGN_LOC.Text = OldtxtCONSIGN_LOC
   txtCONSIGN_PERIOD.Text = OldtxtCONSIGN_PERIOD
   txtCreateDate.Text = OldtxtCreateDate
   txtCreateUser.Text = OldtxtCreateUser
   txtDESC1.Text = Oldtxtdesc1
   txtDESC2.Text = OldtxtDESC2
   txtF128_NO.Text = OldtxtF128_NO
   txtFINE_PERCENT1.Text = OldtxtFINE_PERCENT1
   txtFINE_PERCENT2.Text = OldtxtFINE_PERCENT2
   txtFINE_PERDAY.Text = OldtxtFINE_PERDAY
   txtMakeCode.Text = oldtxtMakeCode
   txtMakeName.Text = oldtxtMakeName
   txtPartCode.Text = OldtxtPARTCODE
   txtPartName.Text = OldtxtPARTNAME
   txtPRICE.Text = OldtxtPRICE
   txtQUANTITY.Text = OldtxtQUANTITY
   txtRef.Text = OldtxtRef
   txtREMARK1.Text = OldtxtREMARK1
   txtREMARK2.Text = OldtxtREMARK2
   txtREMARK3.Text = OldtxtREMARK3
   txtREMARK4.Text = OldtxtREMARK4
   txtREMARK5.Text = OldtxtREMARK5
   txtSUPPLIER_ADDRESS.Text = OldtxtSUPPLIER_ADDRESS
   txtSUPPLIER_CODE.Text = OldtxtSUPPLIER_CODE
   txtSUPPLIER_NAME.Text = OldtxtSUPPLIER_NAME
   txtTOTAL_PRICE.Text = OldtxtTOTAL_PRICE
   txtUpdateDate.Text = OldtxtUpdateDate
   txtUpdateUser.Text = OldtxtUpdateUser
   If OldmskF128_DATE = "" Then
      mskF128_DATE.Text = gConstMskDate
   Else
      mskF128_DATE.Text = OldmskF128_DATE
   End If
   '19/04/2548
   txtGFMIS_ACC_NO.Text = OldtxtGFMIS_ACC_NO
   txtGFMIS_ACC_NAME.Text = OldtxtGFMIS_ACC_NAME
   txtGFMIS_BANK_NAME.Text = OldtxtGFMIS_BANK_NAME
   '19/04/2548

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearOld()
On Error GoTo ErrHandle

   OldcboAUTH_NAME = ""
   OldtxtAUTH_POS = ""
   OldtxtTOT_AMOUNT_REAL = ""
   OldtxtCONSIGN_LOC = ""
   OldtxtCONSIGN_PERIOD = ""
   OldtxtCreateDate = ""
   OldtxtCreateUser = ""
   Oldtxtdesc1 = ""
   OldtxtDESC2 = ""
   OldtxtF128_NO = ""
   OldtxtFINE_PERCENT1 = ""
   OldtxtFINE_PERCENT2 = ""
   OldtxtFINE_PERDAY = ""
   oldtxtMakeCode = ""
   oldtxtMakeName = ""
   OldtxtPARTCODE = ""
   OldtxtPARTNAME = ""
   OldtxtPRICE = ""
   OldtxtQUANTITY = ""
   OldtxtRef = ""
   OldtxtREMARK1 = ""
   OldtxtREMARK2 = ""
   OldtxtREMARK3 = ""
   OldtxtREMARK4 = ""
   OldtxtREMARK5 = ""
   OldtxtSUPPLIER_ADDRESS = ""
   OldtxtSUPPLIER_CODE = ""
   OldtxtSUPPLIER_NAME = ""
   OldtxtTOTAL_PRICE = ""
   OldtxtUpdateDate = ""
   OldtxtUpdateUser = ""
   OldmskF128_DATE = gConstMskDate
   '19/04/2548
   txtGFMIS_ACC_NO.Text = ""
   txtGFMIS_ACC_NAME.Text = ""
   txtGFMIS_BANK_NAME.Text = ""
   '19/04/2548
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function Get_Vat() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sVAT_DATE As String
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

   Get_Vat = False
      
   If Trim$(mskF128_DATE.Text) = gConstMskDate Then
      GoTo BEFORE_EXIT
   End If
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   sVAT_DATE = DateDMY2YMD(Trim$(mskF128_DATE.Text))
   
   If sVAT_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "VAT_DATE", sVAT_DATE) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_GetVat", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetVat" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetVat", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      GoTo BEFORE_EXIT
   End If
   
'   sData = gSASc.SASDGetValue(rcode, "ROWS")
'   Rowcount = val(sData)

   'OUTPUT
   If mF128_605.VAT_TYPE = "" Then
      mF128_605.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE")
      If Trim$(mF128_605.VAT_RATE) <> "" Then
         mF128_605.VAT_TYPE = "V"
      Else
         mF128_605.VAT_TYPE = "N"
      End If
   End If
   
   Get_Vat = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Vat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Sub cboAUTH_NAME_Change()
  txtAUTH_POS.Text = cboAUTH_NAME.Text2
End Sub

Private Sub cboAUTH_NAME_Click()
  txtAUTH_POS.Text = cboAUTH_NAME.Text2
End Sub

Private Sub txtF128_NO_Change()
On Error GoTo ErrHandle

   If ((iMode = Ready Or iMode = Initial) And lost_focus_f128_no <> "") Then
         lost_focus_f128_no = ""
         mOld_Doc_no = ""
         'Call ClearAll
         Call ClearAll_Except("txtF128_NO")
         Call Clear_mF128_605
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         mLock.UnlockUI
         'txtF128_No.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF128_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtF128_NO_GotFocus()
On Error GoTo ErrHandle
   If txtF128_NO.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtF128_NO)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF128_NO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128_NO_KeyPress(KeyAscii As Integer)
Dim obj As control
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii = 13 And iMode <> edit And iMode <> Add Then
      
      If Not CheckKeyPress_Permission(cmdView1.tag, KeyAscii) Then
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtF128_NO.Text) = "" Then
            iMode = Initial
            Call ClearField
            mLock.UnlockUI
            If txtF128_NO.Enabled And txtF128_NO.Visible Then
               txtF128_NO.SetFocus
            End If
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
            GoTo BEFORE_EXIT
      Else
            If Trim$(mOld_Doc_no) <> Trim$(txtF128_NO.Text) Then
                If Not LoadData() Then
                   iMode = Initial
                   Call ClearField_Except("txtF128_NO")
                   mLock.UnlockUI
                   If txtF128_NO.Enabled And txtF128_NO.Visible Then
                      txtF128_NO.SetFocus
                   End If
                   Call SetMode(Me, iMode)
                   Call SetButton(iMode)
                   mOld_Doc_no = ""
                   GoTo BEFORE_EXIT
                Else
                   lost_focus_f128_no = Trim$(txtF128_NO.Text)
                   mOld_Doc_no = Trim$(txtF128_NO.Text)
                   iMode = Ready
                   Call SetMode(Me, iMode)
                   Call SetButton(iMode)
                   Call LoadData
                   Call SelectData
                End If
            End If
      End If
   End If
   
BEFORE_EXIT:
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF128_NO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub txtFINE_PERCENT1_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   If txtFINE_PERCENT1.Enabled Then
   
      If Trim$(txtFINE_PERCENT1.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      
      If Not IsNumeric(txtFINE_PERCENT1.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "อัตราค่าปรับ การซื้อ ในอัตราร้อยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFINE_PERCENT1.Enabled = True
         txtFINE_PERCENT1.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      strTEMP = Trim$(txtFINE_PERCENT1.Text)
      strTEMP = Format_Number(strTEMP, 2, True)
      If Len(strTEMP) > 6 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "อัตราค่าปรับ การซื้อ ในอัตราร้อยละ", " [ตัวเลขทศนิยม 3,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFINE_PERCENT1.Enabled = True
         txtFINE_PERCENT1.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      txtFINE_PERCENT1.Text = Format_Number(Trim$(txtFINE_PERCENT1.Text), 2, True)
      'txtFINE_PERDAY.Text = Format_Number(val(val(Trim$(txtFINE_PERCENT1.Text) * val(txtTOT_AMOUNT_REAL.Text))), 2)
      
      
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFINE_PERCENT1_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtFINE_PERCENT2_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   If txtFINE_PERCENT2.Enabled Then
   
      If Trim$(txtFINE_PERCENT2.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      
      If Not IsNumeric(txtFINE_PERCENT2.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "การจ้าง ในอัตราร้อยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFINE_PERCENT2.Enabled = True
         txtFINE_PERCENT2.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      strTEMP = Trim$(txtFINE_PERCENT2.Text)
      strTEMP = Format_Number(strTEMP, 2, True)
      If Len(strTEMP) > 6 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "การจ้าง ในอัตราร้อยละ", " [ตัวเลขทศนิยม 3,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFINE_PERCENT2.Enabled = True
         txtFINE_PERCENT2.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      txtFINE_PERCENT2.Text = Format_Number(Trim$(txtFINE_PERCENT2.Text), 2, True)
   
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFINE_PERCENT2_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtFINE_PERDAY_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   If txtFINE_PERDAY.Enabled Then
   
      If Trim$(txtFINE_PERDAY.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      
      If Not IsNumeric(txtFINE_PERDAY.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "การจ้าง ในอัตราวันละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFINE_PERDAY.Enabled = True
         txtFINE_PERDAY.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      strTEMP = Trim$(txtFINE_PERDAY.Text)
      strTEMP = Format_Number(strTEMP, 2, True)
      If Len(strTEMP) > 21 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "การจ้าง ในอัตราวันละ", " [ตัวเลขทศนิยม 16,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFINE_PERDAY.Enabled = True
         txtFINE_PERDAY.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      txtFINE_PERDAY.Text = Format_Number(Trim$(txtFINE_PERDAY.Text), 2, True)
   
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFINE_PERDAY_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMAKECODE_Click()
On Error GoTo ErrHandle
   If txtMakeCode.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtMakeCode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMAKECODE_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPRICE_GotFocus()
On Error GoTo ErrHandle
   If txtPRICE.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPRICE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPRICE_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_LostFocus()
On Error GoTo ErrHandle

Dim strTEMP As String
   
     
      If Trim$(txtPRICE.Text) = "" Then GoTo BEFORE_EXIT
      
      If Not IsNumeric(txtPRICE.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาจริง หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtPRICE.Enabled = True
         txtPRICE.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      strTEMP = Trim$(txtPRICE.Text)
      strTEMP = Format_Number(strTEMP, 2, True)
      If Len(strTEMP) > 12 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาจริง หน่วยละ", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtPRICE.Enabled = True
         txtPRICE.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      
      If Trim$(txtQUANTITY.Text) = "" Then
            mLock.UnlockUI
            If cmdEditDetail.Enabled Then
               cmdEditDetail.SetFocus
            End If
'            txtF128_NO.SetFocus
'            SendKeys "{TAB}"
            GoTo BEFORE_EXIT
      End If
         
         ''Call SaveOld
         ''mCGridEx.Rebind
         ''Call GetOld
         

         txtPRICE.Text = ChangeFormat(Trim$(txtPRICE.Text))
         txtTOTAL_PRICE.Text = Format_Number(CStr((CDbl(txtQUANTITY.Text) * CDbl(txtPRICE.Text))), 2, True)
''         If cmdEditDetail.Enabled Then
''            mLock.UnlockUI
''            cmdEditDetail.SetFocus
''         Else
''            mLock.UnlockUI
''            If cmdAdd.Enabled Then
''               cmdAdd.SetFocus
''            Else
''               SendKeys "{TAB}"
''            End If
''         End If
            mLock.UnlockUI
            If cmdEditDetail.Enabled Then
               cmdEditDetail.SetFocus
            End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
'#################################### Validate ##########################################'
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim OLD_TAB As Long

   ValidateData = False
   'OLD_TAB = SmartTab1.Selected
   
                  
   If Trim$(txtF128_NO.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label1.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF128_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If Trim$(mskF128_DATE.Text) = gConstMskDate Then
'      Call MsgBox(GetMsg(Missing_Data, Label6.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      mskF128_DATE.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If Trim$(mskF128_DATE.Text) = gConstMskDate Then
      Call MsgBox(GetMsg(Missing_Data, Label6.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskF128_DATE.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date_MaskEd(mskF128_DATE, Label6.Caption, True) Then
         mLock.UnlockUI
         mskF128_DATE.Enabled = True
         mskF128_DATE.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If mF128_605.F101_ID = "" Then
      Call MsgBox(GetMsg(Missing_Data, Frame2.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdSearchF101.Enabled And cmdSearchF101.Visible Then
          cmdSearchF101.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtRef.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Frame2.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdSearchF101.Enabled And cmdSearchF101.Visible Then
          cmdSearchF101.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   '###########################
   SmartTab1.Selected(0) = True
   '###########################
   
   If Trim$(txtSUPPLIER_CODE.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label2.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtSUPPLIER_CODE.Enabled And txtSUPPLIER_CODE.Visible Then
         txtSUPPLIER_CODE.SetFocus
      End If
      OLD_lCLICKED_TAB = 0
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtSUPPLIER_NAME.Text) = "" Then
      Call MsgBox(GetMsg(Invalid_Data, Label2.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSUPPLIER_CODE.SetFocus
      OLD_lCLICKED_TAB = 0
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboAUTH_NAME.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label4.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboAUTH_NAME.Enabled Then
         cboAUTH_NAME.SetFocus
      End If
      OLD_lCLICKED_TAB = 0
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtAUTH_POS.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label5.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAUTH_POS.SetFocus
      OLD_lCLICKED_TAB = 0
      GoTo BEFORE_EXIT
   End If
   
   '###########################
   SmartTab1.Selected(1) = True
   '###########################

   If Trim$(txtCONSIGN_LOC.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label8.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCONSIGN_LOC.SetFocus
      OLD_lCLICKED_TAB = 1
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtCONSIGN_PERIOD.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label9.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCONSIGN_PERIOD.SetFocus
      OLD_lCLICKED_TAB = 1
      GoTo BEFORE_EXIT
   End If
   
   If txtFINE_PERCENT1.Enabled Then
      If Trim$(txtFINE_PERCENT1.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, Label10.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFINE_PERCENT1.SetFocus
         OLD_lCLICKED_TAB = 1
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtFINE_PERDAY.Enabled Then
      If Trim$(txtFINE_PERDAY.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, Label11.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFINE_PERDAY.SetFocus
         OLD_lCLICKED_TAB = 1
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtFINE_PERCENT2.Enabled Then
      If Trim$(txtFINE_PERCENT2.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, Label14.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtFINE_PERCENT2.SetFocus
         OLD_lCLICKED_TAB = 1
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

Private Sub txtQUANTITY_Click()
On Error GoTo ErrHandle
   If txtQUANTITY.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtQUANTITY)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQUANTITY_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQUANTITY_LostFocus()
On Error GoTo ErrHandle
           
      If Trim$(txtQUANTITY.Text) = "" Then
            GoTo BEFORE_EXIT
      End If
      
         txtPRICE.Text = ChangeFormat(Trim$(txtPRICE.Text))
         txtTOTAL_PRICE.Text = Format_Number(CStr((CDbl(txtQUANTITY.Text) * CDbl(txtPRICE.Text))), 2, True)
         If cmdEditDetail.Enabled Then
            mLock.UnlockUI
            cmdEditDetail.SetFocus
         Else
            mLock.UnlockUI
            If cmdAdd.Enabled Then
               cmdAdd.SetFocus
            Else
               SendKeys "{TAB}"
            End If
         End If
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQUANTITY_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSUPPLIER_CODE_Change()
On Error GoTo ErrHandle
   
   If lost_focus_supplier <> "" Then
      lost_focus_supplier = ""
      mF128_605.SUPPLIER_ID = ""
      txtSUPPLIER_ADDRESS.Text = ""
      txtSUPPLIER_CODE.Text = ""
      txtSUPPLIER_NAME.Text = ""
      
      txtGFMIS_ACC_NAME.Text = ""
      txtGFMIS_ACC_NO.Text = ""
      txtGFMIS_BANK_NAME.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSUPPLIER_CODE_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSUPPLIER_CODE_GotFocus()
On Error GoTo ErrHandle
   If txtSUPPLIER_CODE.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtSUPPLIER_CODE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSUPPLIER_CODE_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
'############################## MyEditPriceClick #################################'
Private Function MyEditPriceClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim sBudget_Type As String
Dim sORG_ID As String
Dim sUSER_NAME As String


   MyEditPriceClick = False
   
'   mCArray.Clear
'   mCGridEx.Rebind
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   sUSER_NAME = gUser.UserName
   sBudget_Type = gCurrBudgetEquipType
   sORG_ID = gUser.Org_ID
   
   If mF128_605.F128_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F128_ID", mF128_605.F128_ID) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   If sBudget_Type <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   End If
   
   If sUSER_NAME <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   End If
   
   If sORG_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_UpdF128_Price", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_UpdF128_Price" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   Else
'      MsgBox "แก้ไขราคาเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION
'   End If
   If Not CallService(gSASc, "E6_UpdF128_Price", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(edit_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            MsgBox pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   MsgBox "แก้ไขราคาเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION
     
   MyEditPriceClick = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyEditPriceClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub txtSUPPLIER_CODE_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim obj As control
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii = 13 Then
      If Trim$(txtSUPPLIER_CODE.Text) <> "" Then
            
         If Not Get_Supplier Then
            txtSUPPLIER_CODE.Text = ""
            txtSUPPLIER_NAME.Text = ""
            txtSUPPLIER_ADDRESS.Text = ""
            
            txtGFMIS_ACC_NAME.Text = ""
            txtGFMIS_ACC_NO.Text = ""
            txtGFMIS_BANK_NAME.Text = ""
            
            mF128_605.SUPPLIER_ID = ""
            mLock.UnlockUI
            If txtSUPPLIER_CODE.Enabled And txtSUPPLIER_CODE.Visible Then
               txtSUPPLIER_CODE.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSUPPLIER_CODE_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub


'############################## SelectData_InGrid #################################'
Private Sub SelectData_InGrid()
On Error GoTo ErrHandle
Dim strTEMP As String

   If grdData.row = -1 Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount > 0 Then
         If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
               With grdData
                  mF128_605.QUANTITY = mCArray.data(grdData.RowIndex(grdData.row), CONST_QUANTITY)
                  txtQUANTITY.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_QUANTITY)
                  If Trim$(txtQUANTITY.Text) <> "" Then
                     txtQUANTITY.Text = Format_Number(txtQUANTITY.Text, 0, True)
                  End If
                  
                  mF128_605.UNIT_SHORT_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNIT_SHORT_NAME)
                  
                  mF128_605.make_code = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_CODE)
                  txtMakeCode.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_CODE)
                  
                  mF128_605.PART_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_NAME)
                  txtPartName.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_NAME)
                  
                  mF128_605.PRICE = mCArray.data(grdData.RowIndex(grdData.row), CONST_PRICE)
                  txtPRICE.Text = ChangeFormat(mCArray.data(grdData.RowIndex(grdData.row), CONST_PRICE))
                              
                  mF128_605.TOTAL_PRICE = mCArray.data(grdData.RowIndex(grdData.row), CONST_TOTAL_PRICE)
                  txtTOTAL_PRICE.Text = ChangeFormat(mCArray.data(grdData.RowIndex(grdData.row), CONST_TOTAL_PRICE))
                  
                  mF128_605.F128_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_F128_ID)
                  mF128_605.PART_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_ID)
                  
                  mF128_605.PART_CODE = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_CODE)
                  txtPartCode.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_PART_CODE)
                  
                  mF128_605.MAKE_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_ID)
                  
                  mF128_605.MAKE_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_NAME)
                  txtMakeName.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_MAKE_NAME)
                  
                  mF128_605.UNIT_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNIT_ID)
                  mF128_605.UNIT_CODE = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNIT_CODE)
                  mF128_605.REMARK = mCArray.data(grdData.RowIndex(grdData.row), CONST_REMARK)
               End With
               
               txtFINE_PERCENT1.Enabled = True
               Label10.ForeColor = &HFF0000
               txtFINE_PERCENT2.Enabled = False
               Label11.ForeColor = &H0&
               txtFINE_PERDAY.Enabled = False
               Label14.ForeColor = &H0&
               'kam comment  19/07/2547
'               If iMode <> Add Then
'                  txtFINE_PERCENT1.Text = mF128_605.FINE_PERCENT
'               End If
               'txtFINE_PERCENT2.Text = mF128_605.FINE_PERCENT
               'txtFINE_PERDAY.Text = mF128_605.FINE_PERDAY
               
         ElseIf gCurrReq_Type = gFlagForRepair.Private Then
                  With grdData
                     mF128_605.QUANTITY = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_QUANTITY)
                     txtQUANTITY.Text = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_QUANTITY)
                     If Trim$(txtQUANTITY.Text) <> "" Then
                        txtQUANTITY.Text = Format_Number(txtQUANTITY.Text, 0, True)
                     End If
                     
                     mF128_605.unit = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_UNIT)
                     
                     mF128_605.Description = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_DESCRIPTION)
                     'txtMAKECODE.Text = mCArray.data(grdData.RowIndex(grdData.Row), SERVICE_CONST_DESCRIPTION)
                     
                     mF128_605.PRICE = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_PRICE)
                     txtPRICE.Text = ChangeFormat(mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_PRICE))
                                 
                     mF128_605.TOTAL_PRICE = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_TOTAL_PRICE)
                     txtTOTAL_PRICE.Text = ChangeFormat(mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_TOTAL_PRICE))
                     
                     mF128_605.F128_ID = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_F128_ID)
                     
                     txtDESCRIPTION.Text = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_DESCRIPTION)
                     
                  End With
                  
                  txtFINE_PERCENT1.Enabled = False
                  Label10.ForeColor = &H0&
                  txtFINE_PERCENT2.Enabled = True
                  Label11.ForeColor = &HFF0000
                  txtFINE_PERDAY.Enabled = True
                  Label14.ForeColor = &HFF0000
                  'kam comment  19/07/2547
'                  If iMode <> Add Then
'                     'txtFINE_PERCENT1.Text = mF128_605.FINE_PERCENT
'                     txtFINE_PERCENT2.Text = mF128_605.FINE_PERCENT
'                     txtFINE_PERDAY.Text = mF128_605.FINE_PERDAY
'                  End If
         End If
            
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData_InGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTOT_AMOUNT_COLUMN_Change()
On Error GoTo ErrHandle
Dim strTEMP As String

   strTEMP = Trim$(txtTOT_AMOUNT_COLUMN.Text)
   If strTEMP = "" Then
      txtTOT_AMOUNT_REAL.Text = ""
   Else
      'txtTOT_AMOUNT_REAL.Text = Format_Number((CDbl_EX(strTEMP) + ((CDbl_EX(strTEMP) * CDbl_EX(Trim$(txtVAT.Text))) / 100)), 2, True)
      
  
        If mF128_605.VAT_TYPE = "N" Then
           txtTOT_AMOUNT_REAL.Text = Format_Number((CDbl_EX(strTEMP)), 2, True)
        ElseIf mF128_605.VAT_TYPE = "E" Then
           txtTOT_AMOUNT_REAL.Text = Format_Number((CDbl_EX(strTEMP) + ((CDbl_EX(strTEMP) * CDbl_EX(Trim$(txtVAT.Text))) / 100)), 2, True)
        Else
           'txtTOT_AMOUNT_REAL.Text = Format_Number((CDbl_EX(Trim$(txtTOT_AMOUNT_COLUMN.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, True)
           txtTOT_AMOUNT_REAL.Text = Format_Number((CDbl_EX(strTEMP)), 2, True)
        End If
      
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTOT_AMOUNT_COLUMN_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CDbl_EX(strTEMP As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strTEMP) = "" Then
      CDbl_EX = "0"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strTEMP)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function DecodeConsignPeriodType(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case CONSIGN_PERIOD_TYPE_W
         DecodeConsignPeriodType = CBO_CONSIGN_PERIOD_TYPE_W
      Case CONSIGN_PERIOD_TYPE_N
         DecodeConsignPeriodType = CBO_CONSIGN_PERIOD_TYPE_N
      Case Else
         DecodeConsignPeriodType = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeConsignPeriodType")
   Err.Raise gErrhandler.LastErrNo, "DecodeConsignPeriodType", gErrhandler.LastErrMsg
End Function
