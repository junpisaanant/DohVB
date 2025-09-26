VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS602 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   15495
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   12690
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   15495
   ScaleWidth      =   12690
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFF0E1&
      Height          =   1380
      Left            =   80
      TabIndex        =   136
      Top             =   1470
      Width           =   11435
      Begin VB.CheckBox chkRegBgStep 
         BackColor       =   &H00FFF0E1&
         Caption         =   "ขอสอบราคาก่อนกันเงินงบประมาณ"
         Height          =   255
         Left            =   8430
         TabIndex        =   21
         Top             =   940
         Width           =   2800
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00FFF0E1&
         Caption         =   "จัดซื้อ/จัดจ้าง "
         ForeColor       =   &H00FF0000&
         Height          =   1050
         Index           =   0
         Left            =   90
         TabIndex        =   137
         Top             =   150
         Width           =   3810
         Begin VB.OptionButton Option1 
            BackColor       =   &H00E8EFE0&
            Caption         =   "จัดซื้อภายในศูนย์ฯ"
            Height          =   210
            Index           =   0
            Left            =   60
            MaskColor       =   &H00FFF0E1&
            TabIndex        =   13
            Top             =   690
            Width           =   1920
         End
         Begin VB.OptionButton Option1 
            BackColor       =   &H00E8EFE0&
            Caption         =   "จัดซื้อข้ามศูนย์ฯ"
            Height          =   210
            Index           =   2
            Left            =   2025
            MaskColor       =   &H00FFF0E1&
            TabIndex        =   14
            Top             =   690
            Width           =   1725
         End
         Begin VB.ComboBox cboProcureType 
            Height          =   315
            Left            =   1215
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   285
            Width           =   2475
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทการขอ"
            Height          =   300
            Left            =   30
            TabIndex        =   138
            Top             =   315
            Width           =   1125
         End
      End
      Begin VB.ComboBox cboDay 
         Height          =   315
         Left            =   10140
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   560
         Width           =   1185
      End
      Begin VB.ComboBox cboProcureMethod 
         Height          =   315
         Left            =   4620
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   200
         Width           =   3500
      End
      Begin EMS.SmartTextBox txtFinishDate 
         Height          =   315
         Left            =   9580
         TabIndex        =   19
         Top             =   560
         Width           =   510
         _ExtentX        =   900
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtExpectPrice 
         Height          =   315
         Left            =   9580
         TabIndex        =   17
         Top             =   200
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   3
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtProcureReason 
         Height          =   315
         Left            =   4620
         TabIndex        =   18
         Top             =   910
         Width           =   3500
         _ExtentX        =   6165
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   80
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
      Begin EMS.SmartTextBox SmartTextBox7 
         Height          =   315
         Left            =   4620
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   560
         Width           =   3500
         _ExtentX        =   6165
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
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ให้แล้วเสร็จภายใน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8180
         TabIndex        =   144
         Top             =   620
         Width           =   1335
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วงเงินที่จะซื้อ/จ้าง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8300
         TabIndex        =   143
         Top             =   260
         Width           =   1215
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เนื่องจาก"
         Height          =   195
         Left            =   3915
         TabIndex        =   142
         Top             =   970
         Width           =   630
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "โดยวิธี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4080
         TabIndex        =   141
         Top             =   260
         Width           =   465
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างถึง"
         Height          =   195
         Left            =   4125
         TabIndex        =   140
         Top             =   620
         Width           =   420
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   11060
         TabIndex        =   139
         Top             =   260
         Width           =   285
      End
   End
   Begin VB.Frame Frame8 
      BackColor       =   &H00FFF0E1&
      Height          =   1380
      Left            =   120
      TabIndex        =   195
      Top             =   7080
      Width           =   11435
      Begin EMS.SmartTextBox txtCommitPosition6 
         Height          =   315
         Left            =   4620
         TabIndex        =   68
         Top             =   915
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.SmartTextBox txtCommitPosition5 
         Height          =   315
         Left            =   4620
         TabIndex        =   66
         Top             =   555
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.SmartTextBox txtCommitPosition4 
         Height          =   315
         Left            =   4620
         TabIndex        =   64
         Top             =   195
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.ComboSelect cboCommitName6 
         Height          =   315
         Left            =   360
         TabIndex        =   67
         Top             =   915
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
         RoleName        =   "คณะกรรมการประเมินราคากลาง คนที่ 3"
      End
      Begin EMS.ComboSelect cboCommitName5 
         Height          =   315
         Left            =   360
         TabIndex        =   65
         Top             =   555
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
         RoleName        =   "คณะกรรมการประเมินราคากลาง คนที่ 2"
      End
      Begin EMS.ComboSelect cboCommitName4 
         Height          =   315
         Left            =   360
         TabIndex        =   63
         Top             =   195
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
         RoleName        =   "คณะกรรมการประเมินราคากลาง คนที่ 1"
      End
      Begin VB.Label Label43 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ กรรมการ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   7860
         TabIndex        =   204
         Top             =   555
         Width           =   2385
      End
      Begin VB.Label Label44 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ กรรมการ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   7860
         TabIndex        =   203
         Top             =   915
         Width           =   2400
      End
      Begin VB.Label Label42 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ ประธานกรรมการ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   7860
         TabIndex        =   202
         Top             =   195
         Width           =   2850
      End
      Begin VB.Label Label41 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   3960
         TabIndex        =   201
         Top             =   915
         Width           =   615
      End
      Begin VB.Label Label40 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3960
         TabIndex        =   200
         Top             =   555
         Width           =   615
      End
      Begin VB.Label Label39 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3960
         TabIndex        =   199
         Top             =   195
         Width           =   615
      End
      Begin VB.Label Label38 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "3"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   120
         TabIndex        =   198
         Top             =   915
         Width           =   135
      End
      Begin VB.Label Label37 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "2"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   120
         TabIndex        =   197
         Top             =   555
         Width           =   135
      End
      Begin VB.Label Label36 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   196
         Top             =   195
         Width           =   135
      End
   End
   Begin VB.Frame Frame10 
      BackColor       =   &H00FFF0E1&
      Height          =   1380
      Left            =   120
      TabIndex        =   185
      Top             =   14130
      Width           =   11435
      Begin VB.CommandButton cmdDomain 
         Caption         =   "คณะกรรมการกำหนดขอบเขตงาน"
         Height          =   540
         Left            =   9720
         TabIndex        =   215
         TabStop         =   0   'False
         Top             =   690
         Width           =   1580
      End
      Begin EMS.SmartTextBox txtCommitPosition9 
         Height          =   315
         Left            =   4620
         TabIndex        =   108
         Top             =   915
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.SmartTextBox txtCommitPosition8 
         Height          =   315
         Left            =   4620
         TabIndex        =   106
         Top             =   555
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.SmartTextBox txtCommitPosition7 
         Height          =   315
         Left            =   4620
         TabIndex        =   104
         Top             =   180
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.ComboSelect cboCommitName8 
         Height          =   315
         Left            =   360
         TabIndex        =   105
         Top             =   555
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
         RoleName        =   "คณะกรรมการเปิดซองราคา คนที่ 2"
      End
      Begin EMS.ComboSelect cboCommitName7 
         Height          =   315
         Left            =   360
         TabIndex        =   103
         Top             =   180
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
         RoleName        =   "คณะกรรมการเปิดซองราคา คนที่ 1"
      End
      Begin EMS.ComboSelect cboCommitName9 
         Height          =   315
         Left            =   360
         TabIndex        =   107
         Top             =   915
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
         RoleName        =   "คณะกรรมการเปิดซองราคา คนที่ 3"
      End
      Begin VB.Label Label45 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ กรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7800
         TabIndex        =   194
         Top             =   975
         Width           =   1785
      End
      Begin VB.Label Label46 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ กรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7800
         TabIndex        =   193
         Top             =   615
         Width           =   1785
      End
      Begin VB.Label Label47 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ ประธานกรรมการ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7800
         TabIndex        =   192
         Top             =   240
         Width           =   2340
      End
      Begin VB.Label Label48 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3960
         TabIndex        =   191
         Top             =   975
         Width           =   600
      End
      Begin VB.Label Label49 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3960
         TabIndex        =   190
         Top             =   615
         Width           =   600
      End
      Begin VB.Label Label50 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3960
         TabIndex        =   189
         Top             =   240
         Width           =   600
      End
      Begin VB.Label Label51 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "3"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   188
         Top             =   975
         Width           =   90
      End
      Begin VB.Label Label52 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "2"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   187
         Top             =   615
         Width           =   90
      End
      Begin VB.Label Label53 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   186
         Top             =   240
         Width           =   75
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFF0E1&
      Height          =   1380
      Left            =   120
      TabIndex        =   175
      Top             =   12720
      Width           =   11435
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   2
         Left            =   9000
         Style           =   2  'Dropdown List
         TabIndex        =   102
         Top             =   915
         Width           =   1815
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         Left            =   9000
         Style           =   2  'Dropdown List
         TabIndex        =   99
         Top             =   555
         Width           =   1815
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         Left            =   9000
         Style           =   2  'Dropdown List
         TabIndex        =   96
         Top             =   195
         Width           =   1815
      End
      Begin EMS.SmartTextBox txtCommitPosition3 
         Height          =   315
         Left            =   4620
         TabIndex        =   101
         Top             =   915
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.SmartTextBox txtCommitPosition2 
         Height          =   315
         Left            =   4620
         TabIndex        =   98
         Top             =   555
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.SmartTextBox txtCommitPosition1 
         Height          =   315
         Left            =   4620
         TabIndex        =   95
         Top             =   195
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.ComboSelect cboCommitName1 
         Height          =   315
         Left            =   360
         TabIndex        =   94
         Top             =   180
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
         RoleName        =   "คณะกรรมการตรวจรับ คนที่ 1"
      End
      Begin EMS.ComboSelect cboCommitName2 
         Height          =   315
         Left            =   360
         TabIndex        =   97
         Top             =   555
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
         RoleName        =   "คณะกรรมการตรวจรับ คนที่ 2"
      End
      Begin EMS.ComboSelect cboCommitName3 
         Height          =   315
         Left            =   360
         TabIndex        =   100
         Top             =   915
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
         RoleName        =   "คณะกรรมการตรวจรับ คนที่ 3"
      End
      Begin VB.Label Label17 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   7860
         TabIndex        =   184
         Top             =   915
         Width           =   1095
      End
      Begin VB.Label Label16 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   7860
         TabIndex        =   183
         Top             =   555
         Width           =   1095
      End
      Begin VB.Label Label15 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความรับผิดชอบ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   7860
         TabIndex        =   182
         Top             =   195
         Width           =   1095
      End
      Begin VB.Label Label14 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3960
         TabIndex        =   181
         Top             =   915
         Width           =   615
      End
      Begin VB.Label Label13 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3960
         TabIndex        =   180
         Top             =   555
         Width           =   615
      End
      Begin VB.Label Label12 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3960
         TabIndex        =   179
         Top             =   195
         Width           =   615
      End
      Begin VB.Label Label22 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "3"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   120
         TabIndex        =   178
         Top             =   915
         Width           =   135
      End
      Begin VB.Label Label21 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "2"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   120
         TabIndex        =   177
         Top             =   555
         Width           =   135
      End
      Begin VB.Label Label20 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   176
         Top             =   195
         Width           =   135
      End
   End
   Begin VB.Frame FrameREMARK 
      BackColor       =   &H00FFF0E1&
      Height          =   1380
      Left            =   120
      TabIndex        =   169
      Top             =   11310
      Width           =   11435
      Begin VB.CommandButton cmdRemark 
         Caption         =   "..."
         Height          =   300
         Index           =   4
         Left            =   10800
         TabIndex        =   210
         TabStop         =   0   'False
         Top             =   570
         Width           =   365
      End
      Begin VB.CommandButton cmdRemark 
         Caption         =   "..."
         Height          =   300
         Index           =   3
         Left            =   10800
         TabIndex        =   209
         TabStop         =   0   'False
         Top             =   217
         Width           =   365
      End
      Begin VB.CommandButton cmdRemark 
         Caption         =   "..."
         Height          =   300
         Index           =   2
         Left            =   5160
         TabIndex        =   208
         TabStop         =   0   'False
         Top             =   937
         Width           =   365
      End
      Begin VB.CommandButton cmdRemark 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   5160
         TabIndex        =   207
         TabStop         =   0   'False
         Top             =   577
         Width           =   365
      End
      Begin VB.CommandButton cmdRemark 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   5160
         TabIndex        =   206
         TabStop         =   0   'False
         Top             =   217
         Width           =   365
      End
      Begin EMS.SmartTextBox txtREMARK1 
         Height          =   315
         Left            =   390
         TabIndex        =   89
         Top             =   210
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   120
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
      Begin EMS.SmartTextBox txtREMARK2 
         Height          =   315
         Left            =   390
         TabIndex        =   91
         Top             =   570
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   120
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
      Begin EMS.SmartTextBox txtREMARK3 
         Height          =   315
         Left            =   390
         TabIndex        =   93
         Top             =   930
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   120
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
      Begin EMS.SmartTextBox txtREMARK4 
         Height          =   315
         Left            =   6045
         TabIndex        =   90
         Top             =   210
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   120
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
      Begin EMS.SmartTextBox txtREMARK5 
         Height          =   675
         Left            =   6045
         TabIndex        =   92
         Top             =   570
         Width           =   4755
         _ExtentX        =   8387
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
      Begin VB.Label Label58 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   165
         TabIndex        =   174
         Top             =   210
         Width           =   75
      End
      Begin VB.Label Label59 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "2"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   173
         Top             =   585
         Width           =   90
      End
      Begin VB.Label Label60 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "3"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   172
         Top             =   945
         Width           =   90
      End
      Begin VB.Label Label61 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "5"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5805
         TabIndex        =   171
         Top             =   585
         Width           =   90
      End
      Begin VB.Label Label62 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "4"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5805
         TabIndex        =   170
         Top             =   225
         Width           =   90
      End
   End
   Begin VB.Frame Frame11 
      BackColor       =   &H00FFF0E1&
      Height          =   1380
      Left            =   120
      TabIndex        =   162
      Top             =   9900
      Width           =   11435
      Begin EMS.SmartTextBox txtReceiveCase2Pos 
         Height          =   315
         Left            =   4620
         TabIndex        =   88
         Top             =   555
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.SmartTextBox txtReceiveCase1Pos 
         Height          =   315
         Left            =   4620
         TabIndex        =   86
         Top             =   195
         Width           =   3015
         _ExtentX        =   5318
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
      Begin EMS.ComboSelect cboReceiveCase2Name 
         Height          =   315
         Left            =   360
         TabIndex        =   87
         Top             =   555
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
         RoleName        =   "ผู้รับของเปิดราคา คนที่ 2"
      End
      Begin EMS.ComboSelect cboReceiveCase1Name 
         Height          =   315
         Left            =   360
         TabIndex        =   85
         Top             =   195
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
         RoleName        =   "ผู้รับของเปิดราคา คนที่ 1"
      End
      Begin VB.Label Label72 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   168
         Top             =   195
         Width           =   135
      End
      Begin VB.Label Label73 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "2"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   120
         TabIndex        =   167
         Top             =   555
         Width           =   135
      End
      Begin VB.Label Label75 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3960
         TabIndex        =   166
         Top             =   195
         Width           =   615
      End
      Begin VB.Label Label76 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3960
         TabIndex        =   165
         Top             =   555
         Width           =   615
      End
      Begin VB.Label Label78 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้รับซองเปิดราคา คนที่ 1"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   7860
         TabIndex        =   164
         Top             =   195
         Width           =   2850
      End
      Begin VB.Label Label80 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้รับซองเปิดราคา คนที่ 2"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   7860
         TabIndex        =   163
         Top             =   555
         Width           =   2385
      End
   End
   Begin VB.Frame fraLongName 
      BackColor       =   &H00FFF0E1&
      Height          =   1380
      Left            =   120
      TabIndex        =   145
      Top             =   8490
      Width           =   11435
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   10740
         Style           =   1  'Graphical
         TabIndex        =   72
         TabStop         =   0   'False
         Top             =   120
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   10740
         Style           =   1  'Graphical
         TabIndex        =   76
         TabStop         =   0   'False
         Top             =   420
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   10740
         Style           =   1  'Graphical
         TabIndex        =   84
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   4
         Left            =   10740
         Style           =   1  'Graphical
         TabIndex        =   80
         TabStop         =   0   'False
         Top             =   720
         Width           =   375
      End
      Begin EMS.ComboSelect cboProposeName 
         Height          =   315
         Left            =   270
         TabIndex        =   69
         Top             =   120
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
         RoleName        =   "ผู้ลงนาม คนที่ 1"
      End
      Begin EMS.ComboSelect cboControlBudgetName 
         Height          =   315
         Left            =   270
         TabIndex        =   73
         Top             =   420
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
         RoleName        =   "ผู้ลงนาม คนที่ 2"
      End
      Begin EMS.SmartTextBox txtAuditPos 
         Height          =   315
         Left            =   4590
         TabIndex        =   78
         Top             =   720
         Width           =   3135
         _ExtentX        =   5530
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
      Begin EMS.ComboSelect cboAuditName 
         Height          =   315
         Left            =   270
         TabIndex        =   77
         Top             =   720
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
         RoleName        =   "ผู้ลงนาม คนที่ 4"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   4
         Left            =   9750
         TabIndex        =   79
         Top             =   720
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtProposePos 
         Height          =   315
         Left            =   4590
         TabIndex        =   70
         Top             =   120
         Width           =   3135
         _ExtentX        =   5530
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
      Begin EMS.SmartTextBox txtControlBudgetPos 
         Height          =   315
         Left            =   4590
         TabIndex        =   74
         Top             =   420
         Width           =   3135
         _ExtentX        =   5530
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
      Begin EMS.SmartTextBox txtApprovePos 
         Height          =   315
         Left            =   4590
         TabIndex        =   82
         Top             =   1020
         Width           =   3135
         _ExtentX        =   5530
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
      Begin EMS.ComboSelect cboApproveName 
         Height          =   315
         Left            =   270
         TabIndex        =   81
         Top             =   1020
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
         RoleName        =   "ผู้ลงนาม คนที่ 3"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   9750
         TabIndex        =   71
         Top             =   120
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   9750
         TabIndex        =   75
         Top             =   420
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   3
         Left            =   9750
         TabIndex        =   83
         Top             =   1020
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label63 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   161
         Top             =   150
         Width           =   135
      End
      Begin VB.Label Label64 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "2"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   120
         TabIndex        =   160
         Top             =   420
         Width           =   135
      End
      Begin VB.Label Label65 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "3"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   120
         TabIndex        =   159
         Top             =   720
         Width           =   135
      End
      Begin VB.Label Label66 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3960
         TabIndex        =   158
         Top             =   120
         Width           =   615
      End
      Begin VB.Label Label67 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         Height          =   255
         Left            =   3960
         TabIndex        =   157
         Top             =   420
         Width           =   615
      End
      Begin VB.Label Label68 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         Height          =   255
         Left            =   3960
         TabIndex        =   156
         Top             =   1050
         Width           =   615
      End
      Begin VB.Label Label70 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "4"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   120
         TabIndex        =   155
         Top             =   1020
         Width           =   135
      End
      Begin VB.Label Label71 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   9420
         TabIndex        =   154
         Top             =   120
         Width           =   315
      End
      Begin VB.Label Label71 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   9420
         TabIndex        =   153
         Top             =   420
         Width           =   315
      End
      Begin VB.Label Label71 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   9420
         TabIndex        =   152
         Top             =   1080
         Width           =   315
      End
      Begin VB.Label Label74 
         BackColor       =   &H00FFF0E1&
         Caption         =   "ผู้ขออนุมัติ"
         Height          =   225
         Left            =   7800
         TabIndex        =   151
         Top             =   165
         Width           =   1095
      End
      Begin VB.Label Label77 
         BackColor       =   &H00FFF0E1&
         Caption         =   "ผู้ควบคุมงบประมาณ"
         Height          =   225
         Left            =   7800
         TabIndex        =   150
         Top             =   465
         Width           =   1395
      End
      Begin VB.Label Label79 
         BackColor       =   &H00FFF0E1&
         Caption         =   "ผู้อนุมัติ"
         Height          =   225
         Left            =   7800
         TabIndex        =   149
         Top             =   1065
         Width           =   1095
      End
      Begin VB.Label Label69 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         Height          =   255
         Left            =   3960
         TabIndex        =   148
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label71 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   9420
         TabIndex        =   147
         Top             =   750
         Width           =   315
      End
      Begin VB.Label Label81 
         BackColor       =   &H00FFF0E1&
         Caption         =   "ผู้ตรวจสอบ"
         Height          =   225
         Left            =   7800
         TabIndex        =   146
         Top             =   765
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdReqReserved 
      Caption         =   "ส่งกันงบฯ"
      Height          =   315
      Left            =   5700
      TabIndex        =   57
      Top             =   6720
      Width           =   1350
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   315
      Left            =   3420
      TabIndex        =   54
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   315
      Left            =   9420
      TabIndex        =   60
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   315
      Left            =   2280
      TabIndex        =   53
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   315
      Left            =   1140
      TabIndex        =   52
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   315
      Left            =   0
      TabIndex        =   51
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   315
      Left            =   10560
      TabIndex        =   61
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   315
      Left            =   10560
      TabIndex        =   62
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   315
      Left            =   4560
      TabIndex        =   55
      Top             =   6720
      Visible         =   0   'False
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancelReqReserved 
      Caption         =   "ยกเลิกส่งกันงบฯ"
      Height          =   315
      Left            =   5700
      TabIndex        =   56
      Top             =   6720
      Width           =   1350
   End
   Begin VB.CommandButton cmdPrint2 
      Caption         =   "พิมพ์ใบแนบ"
      Height          =   315
      Left            =   8040
      TabIndex        =   49
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmd1 
      Caption         =   "ใบเบิก"
      Height          =   315
      Index           =   0
      Left            =   8130
      TabIndex        =   59
      Top             =   6720
      Width           =   1245
   End
   Begin VB.CommandButton cmd1 
      Caption         =   "ใบบันทึกงานซ่อม"
      Height          =   315
      Index           =   1
      Left            =   7830
      TabIndex        =   58
      Top             =   6720
      Width           =   1545
   End
   Begin EMS_Control.SmartTab SmartTab1 
      Height          =   315
      Index           =   0
      Left            =   60
      TabIndex        =   10
      Top             =   1160
      Width           =   2835
      _ExtentX        =   5001
      _ExtentY        =   556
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "การขอจัดซื้อ / จ้างภายในศูนย์เครื่องจักรกล (พ.1-01)"
      Height          =   6675
      Left            =   0
      TabIndex        =   109
      Top             =   -30
      Width           =   11680
      Begin VB.ComboBox cboModule 
         Height          =   315
         Left            =   1650
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   820
         Width           =   2835
      End
      Begin VB.ComboBox cboVAT 
         Height          =   315
         Left            =   3420
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   460
         Width           =   2760
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6210
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   107
         Width           =   375
      End
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   4200
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   107
         Width           =   365
      End
      Begin EMS.SmartTextBox txtReason 
         Height          =   315
         Left            =   8595
         TabIndex        =   8
         Top             =   460
         Width           =   2940
         _ExtentX        =   5186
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
      Begin EMS.SmartTextBox txtInform 
         Height          =   315
         Left            =   7260
         TabIndex        =   4
         Top             =   100
         Width           =   4275
         _ExtentX        =   7541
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
      Begin EMS.SmartTextBox txtSubject 
         Height          =   315
         Left            =   1650
         TabIndex        =   5
         Top             =   460
         Width           =   1275
         _ExtentX        =   2249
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
      Begin EMS.SmartTextBox txtf101_no 
         Height          =   315
         Left            =   1650
         TabIndex        =   0
         Top             =   100
         Width           =   2535
         _ExtentX        =   4471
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
      Begin EMS.SmartTextBox txtDateModify 
         Height          =   315
         Left            =   9270
         TabIndex        =   50
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2220
         _ExtentX        =   3916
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
         Left            =   6225
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2040
         _ExtentX        =   3598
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
         Left            =   3255
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2220
         _ExtentX        =   3916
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
         Left            =   585
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1905
         _ExtentX        =   3360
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   5220
         TabIndex        =   2
         Top             =   107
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
         Left            =   6210
         TabIndex        =   7
         Top             =   460
         Width           =   330
         _ExtentX        =   582
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   315
         Index           =   1
         Left            =   120
         TabIndex        =   11
         Top             =   1190
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   556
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
      Begin VB.Frame Frame2 
         BackColor       =   &H00C1E4F9&
         Caption         =   "รายการจัดจ้าง"
         Height          =   3315
         Left            =   80
         TabIndex        =   125
         Top             =   2910
         Width           =   11435
         Begin VB.CommandButton Command1 
            Caption         =   "ลบรายการ"
            Height          =   315
            Index           =   0
            Left            =   4320
            TabIndex        =   39
            Top             =   1980
            Visible         =   0   'False
            Width           =   1275
         End
         Begin VB.CommandButton Command1 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Index           =   2
            Left            =   3000
            TabIndex        =   26
            Top             =   1980
            Visible         =   0   'False
            Width           =   1275
         End
         Begin GridEX20.GridEX GrdEX2 
            Height          =   1650
            Left            =   60
            TabIndex        =   23
            Top             =   240
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   2910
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
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS602.frx":0000
            FormatStyle(2)  =   "frmEMSS602.frx":015C
            FormatStyle(3)  =   "frmEMSS602.frx":020C
            FormatStyle(4)  =   "frmEMSS602.frx":02C0
            FormatStyle(5)  =   "frmEMSS602.frx":0398
            FormatStyle(6)  =   "frmEMSS602.frx":0450
            FormatStyle(7)  =   "frmEMSS602.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSS602.frx":0550
         End
         Begin EMS.SmartTextBox SmartTextBox6 
            Height          =   315
            Left            =   8820
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   1965
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   999999999999
            MaxLength       =   30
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
         Begin VB.CommandButton Command1 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Index           =   1
            Left            =   10035
            TabIndex        =   32
            Top             =   1980
            Width           =   1275
         End
         Begin VB.CommandButton Command1 
            Caption         =   "ยกเลิกรายการ"
            Height          =   315
            Index           =   4
            Left            =   10035
            TabIndex        =   38
            Top             =   2700
            Width           =   1275
         End
         Begin VB.Frame Frame5 
            BackColor       =   &H00C1E4F9&
            BorderStyle     =   0  'None
            Height          =   465
            Left            =   60
            TabIndex        =   126
            Top             =   2790
            Width           =   9915
            Begin EMS.SmartTextBox SmartTextBox2 
               Height          =   315
               Left            =   4050
               TabIndex        =   30
               TabStop         =   0   'False
               Top             =   30
               Width           =   630
               _ExtentX        =   1111
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               InputStyle      =   1
               MaxValue        =   999999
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
            Begin EMS.SmartTextBox SmartTextBox4 
               Height          =   315
               Left            =   6435
               TabIndex        =   31
               Top             =   30
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   9999999999999.99
               MaxLength       =   30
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
            Begin EMS.SmartTextBox SmartTextBox5 
               Height          =   315
               Left            =   7470
               TabIndex        =   37
               TabStop         =   0   'False
               Top             =   30
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   3
               MaxValue        =   9999999
               MaxLength       =   30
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
            Begin EMS.SmartTextBox SmartTextBox3 
               Height          =   315
               Left            =   1710
               TabIndex        =   28
               Top             =   30
               Width           =   1320
               _ExtentX        =   2328
               _ExtentY        =   556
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
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยนับ"
               Height          =   255
               Left            =   990
               TabIndex        =   214
               Top             =   60
               Width           =   675
            End
            Begin VB.Label Label23 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาที่สืบทราบ หน่วยละ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   4575
               TabIndex        =   128
               Top             =   60
               Width           =   1815
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   3405
               TabIndex        =   127
               Top             =   60
               Width           =   615
            End
         End
         Begin EMS.SmartTextBox txtTOT_AMOUNT_NOVAT2 
            Height          =   315
            Left            =   6420
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   1965
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin VB.CommandButton Command1 
            Caption         =   "บันทึกรายการ"
            Height          =   315
            Index           =   3
            Left            =   10035
            TabIndex        =   36
            Top             =   2325
            Width           =   1275
         End
         Begin MSMask.MaskEdBox MskDoh_id 
            Height          =   300
            Left            =   1770
            TabIndex        =   211
            Top             =   2400
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   4110
            TabIndex        =   27
            Top             =   2400
            Width           =   7185
            _ExtentX        =   12674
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
         Begin VB.Label lblDesc 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายการซ่อม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3240
            TabIndex        =   213
            Top             =   2430
            Width           =   840
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C1E4F9&
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   150
            TabIndex        =   212
            Top             =   2430
            Width           =   1560
         End
         Begin VB.Label Label57 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาสินค้า"
            Height          =   255
            Left            =   5310
            TabIndex        =   135
            Top             =   2025
            Width           =   1035
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมเป็นเงิน"
            Height          =   255
            Left            =   7710
            TabIndex        =   129
            Top             =   1995
            Width           =   1035
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00BCF9FE&
         Caption         =   "รายการจัดซื้อ"
         Height          =   3315
         Left            =   80
         TabIndex        =   118
         Top             =   2910
         Width           =   11435
         Begin GridEX20.GridEX GrdEX1 
            Height          =   2040
            Left            =   45
            TabIndex        =   22
            Top             =   225
            Width           =   11295
            _ExtentX        =   19923
            _ExtentY        =   3598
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
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS602.frx":0728
            FormatStyle(2)  =   "frmEMSS602.frx":0884
            FormatStyle(3)  =   "frmEMSS602.frx":0934
            FormatStyle(4)  =   "frmEMSS602.frx":09E8
            FormatStyle(5)  =   "frmEMSS602.frx":0AC0
            FormatStyle(6)  =   "frmEMSS602.frx":0B78
            FormatStyle(7)  =   "frmEMSS602.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmEMSS602.frx":0C78
         End
         Begin EMS.SmartTextBox txtTotQuotationPrice 
            Height          =   315
            Left            =   9900
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   2355
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin VB.Frame Frame9 
            BackColor       =   &H00BCF9FE&
            BorderStyle     =   0  'None
            Height          =   465
            Left            =   30
            TabIndex        =   120
            Top             =   2760
            Width           =   11295
            Begin VB.CommandButton cmd2 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   10020
               TabIndex        =   45
               Top             =   60
               Width           =   1275
            End
            Begin EMS.SmartTextBox txtPart_name 
               Height          =   315
               Left            =   2820
               TabIndex        =   41
               TabStop         =   0   'False
               Top             =   75
               Width           =   1815
               _ExtentX        =   3201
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
            Begin EMS.SmartTextBox txtAmount 
               Height          =   315
               Left            =   5175
               TabIndex        =   42
               TabStop         =   0   'False
               Top             =   75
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
            Begin EMS.SmartTextBox txtPart_no 
               Height          =   315
               Left            =   1005
               TabIndex        =   40
               TabStop         =   0   'False
               Top             =   75
               Width           =   1800
               _ExtentX        =   3175
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtQuotation 
               Height          =   315
               Left            =   7605
               TabIndex        =   43
               Top             =   75
               Width           =   1020
               _ExtentX        =   1799
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtSumQuotationPrice 
               Height          =   315
               Left            =   8670
               TabIndex        =   44
               TabStop         =   0   'False
               Top             =   75
               Width           =   1305
               _ExtentX        =   2302
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   3
               MaxValue        =   9999999
               MaxLength       =   30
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
            Begin VB.Label Label24 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00000000&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   15
               TabIndex        =   123
               Top             =   105
               Width           =   960
            End
            Begin VB.Label Label29 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   4545
               TabIndex        =   122
               Top             =   105
               Width           =   615
            End
            Begin VB.Label Label30 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ราคาที่สืบทราบ หน่วยละ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   5760
               TabIndex        =   121
               Top             =   105
               Width           =   1815
            End
         End
         Begin EMS.SmartTextBox txtMake_name 
            Height          =   315
            Left            =   1635
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   2415
            Width           =   3030
            _ExtentX        =   5345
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
         Begin EMS.SmartTextBox txtMake_code 
            Height          =   315
            Left            =   1035
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   2415
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtTOT_AMOUNT_NOVAT 
            Height          =   315
            Left            =   7140
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   2355
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin VB.Label Label56 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาสินค้า"
            Height          =   255
            Left            =   6045
            TabIndex        =   134
            Top             =   2415
            Width           =   1035
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   270
            TabIndex        =   130
            Top             =   2475
            Width           =   735
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมเป็นเงิน"
            Height          =   255
            Left            =   8790
            TabIndex        =   119
            Top             =   2415
            Width           =   1035
         End
      End
      Begin VB.Label lblModulePrice 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เกณฑ์การพิจารณา"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   315
         TabIndex        =   205
         Top             =   885
         Width           =   1290
      End
      Begin VB.Label Label55 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6570
         TabIndex        =   133
         Top             =   520
         Width           =   120
      End
      Begin VB.Label Label54 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ภาษี"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3015
         TabIndex        =   132
         Top             =   490
         Width           =   345
      End
      Begin VB.Label lblReqStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ - "
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   8595
         TabIndex        =   131
         Top             =   945
         Width           =   2895
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4860
         TabIndex        =   124
         Top             =   160
         Width           =   315
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   120
         TabIndex        =   117
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2535
         TabIndex        =   116
         Top             =   6300
         Width           =   735
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8295
         TabIndex        =   115
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5520
         TabIndex        =   114
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เหตุผลที่ขออนุมัติซื้อ/จ้าง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6855
         TabIndex        =   113
         Top             =   520
         Width           =   1695
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เรียน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6855
         TabIndex        =   112
         Top             =   160
         Width           =   390
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เรื่อง ขออนุมัติซื้อ/จ้าง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   90
         TabIndex        =   111
         Top             =   490
         Width           =   1515
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ / ขอจ้างเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   60
         TabIndex        =   110
         Top             =   130
         Width           =   1515
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   390
      Width           =   11475
   End
End
Attribute VB_Name = "frmEMSS602"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS602"
Private Const FORM_TITLE = "การขอจัดซื้อ / จ้างภายในศูนย์เครื่องจักรกล (พ.1-01)"
Private Const SCREEN_ID = "EMSS602"
Private mSCREEN_NO As String

Private Const TAB_MAIN = 0
Private Const TAB_LONGNAME = 1
Private Const TAB_REMARK = 2
Private Const TAB_COMMITEEE_RES = 3
Private Const TAB_COMMITEEE_G1 = 4
Private Const TAB_JN = 5
Private Const TAB_COMMITEEE_G2 = 6

Private Const TOP_TWIP = 1470
Private Const LEFT_TWIP = 120

Public mLogin As Boolean
Private mDelete As Boolean
Private mLock As clsLockUI

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mCArray2 As CgrdArray
Private mCGridEx2 As CGridEX
Private mCArray3 As CgrdArray
Private mServiceName As String
Private bFormLoad As Boolean
Private pSASD As Long
Private rcode As Long
Private RowCount As Long
Private mCurTab As Long
Private sData As String
Private sSERVICE_OPTION As String
Private pData() As String
Private pCode As String
Private pMsg As String
Private mAccImplementFlag As Boolean
Private mCboProcureTypeFlag As Boolean
Private mCArrayProcureMethod As CgrdArray
Private mVAT_TYPE As String

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private Type TypeInput_Stack
   F101_ID As String
   Tot_price As String
   Tot_lst As String
End Type
Private mStack As TypeInput_Stack

Private mScreenMasterMode As TypeMode
Private mScreenDetailMode As TypeMode

Private Const CONST_EX1_COL_COUNT = 24
Private Const CONST_EX1_SEQ = 0
Private Const CONST_EX1_QUANTITY_NEW = 1
Private Const CONST_EX1_UNIT_SHORT_NAME = 2
Private Const CONST_EX1_PART_CODE = 3
Private Const CONST_EX1_PART_NAME = 4
Private Const CONST_EX1_LAST_PRICE_DATE = 5
Private Const CONST_EX1_LAST_PRICE = 6
Private Const CONST_EX1_QUOTATION_PRICE = 7
Private Const CONST_EX1_TOT_QUOTATION_PRICE = 8
Private Const CONST_EX1_PART_ID = 9
Private Const CONST_EX1_MAKE_ID = 10
Private Const CONST_EX1_MAKE_CODE = 11
Private Const CONST_EX1_MAKE_NAME = 12
Private Const CONST_EX1_F101_ID = 13
Private Const CONST_EX1_UNIT_ID = 14
Private Const CONST_EX1_UNIT_CODE = 15
Private Const CONST_EX1_DESCRIPTION = 16
Private Const CONST_EX1_UNIT = 17
Private Const CONST_EX1_PRICE = 18
Private Const CONST_EX1_F020_ID = 19
Private Const CONST_EX1_AVAILABLE_STOCK = 20
Private Const CONST_EX1_QUANTITY = 21
Private Const CONST_EX1_LAST_PRICE_NOVAT = 22
Private Const CONST_EX1_NO = 23

Private Const CONST_EX2_COL_COUNT = 16
Private Const CONST_EX2_SEQ = 0
Private Const CONST_EX2_QUANTITY = 1
Private Const CONST_EX2_UNIT = 2
Private Const CONST_EX2_DOH_NO = 3
Private Const CONST_EX2_DESPRIPTION = 4
Private Const CONST_EX2_PRICE = 5
Private Const CONST_EX2_TOT_PRICE = 6
Private Const CONST_EX2_F101_ID = 7
Private Const CONST_EX2_SERVICE_PRIVATE_ID = 8
Private Const CONST_EX2_EQ_SYSTEM_ID = 9
Private Const CONST_EX2_EQ_SYSTEM_NAME = 10
Private Const CONST_EX2_REPAIR_DESC = 11
Private Const CONST_EX2_DOH_ID = 12
Private Const CONST_EX2_FLAG_FOR_DEL = 13
Private Const CONST_EX2_NO = 14
Private Const CONST_EX2_SEQ_NO = 15

Private mcArrayF104_Left As CgrdArray
Private Const CONST_F104_LEFT_COL_COUNT = 4
Private Const CONST_F104_LEFT_ID = 0
Private Const CONST_F104_LEFT_NO = 1
Private Const CONST_F104_LEFT_DATE = 2
Private Const CONST_F104_LEFT_D0C_STATUS = 3

Private mcArrayF104_Right As CgrdArray
Private Const CONST_F104_RIGHT_COL_COUNT = 4
Private Const CONST_F104_RIGHT_ID = 0
Private Const CONST_F104_RIGHT_NO = 1
Private Const CONST_F104_RIGHT_DATE = 2
Private Const CONST_F104_RIGHT_D0C_STATUS = 3

Private mcArrayF020_Left As CgrdArray
Private Const CONST_F020_LEFT_COL_COUNT = 4
Private Const CONST_F020_LEFT_ID = 0
Private Const CONST_F020_LEFT_NO = 1
Private Const CONST_F020_LEFT_DATE = 2
Private Const CONST_F020_LEFT_DOC_STATUS = 3

Private mcArrayF020_Right As CgrdArray
Private Const CONST_F020_RIGHT_COL_COUNT = 4
Private Const CONST_F020_RIGHT_ID = 0
Private Const CONST_F020_RIGHT_NO = 1
Private Const CONST_F020_RIGHT_DATE = 2
Private Const CONST_F020_RIGHT_DOC_STATUS = 3

Private Const CONST_PROPOSE_DATE = 1
Private Const CONST_CTRL_BUDGET_DATE = 2
Private Const CONST_APPROVE_DATE = 3
Private Const CONST_AUDIT_DATE = 4

Private Const ACC_SERVICE_OPTION_APPROVE = "A"
Private Const ACC_SERVICE_OPTION_CANCEL = "C"

Dim mavarData1() As Variant
Dim mavarData2() As Variant
Dim mRowCount As Long

Private tmpString As String
'ข้อมูล showdata all
Private msDoc_id As String
Private msDoc_date As String
Private msMoney_type As String
Private msSubject As String
Private msExpectPrice As String

Private msPart_no As String
Private msPart_name As String
Private msAmount As String
Private msUnit As String
Private msQuotation As String
Private msQuotationPrice As String
Private mCase As Enum_ScrMode
Private sF101_NO As String
Private Rowcount_INTORG As Long
Private Rowcount_OVERORG As Long
Private Rowcount_PRIVATE As Long    ' = SYSTEM (รายการระบบที่ตรวจสภาพ)
Private Rowcount_SERVICE_ID As Long    ' = SERVICE_PRIVATE_ID (ใบบันทึกการซ่อมรายเครื่องจักรกล)

Private Rowcount_Req_Id As Long
Private mTot_quotation_price As String
Private mTot_quotation_price_ex2 As String
Private mCheckPro_Status As Boolean

Private mProcureMethod  As String
Private mProcureMethodDesc  As String
Private mF122FlagQualify  As String
Private mReqStatus As String
Private mReqBgStep As String

Private mF104_CHOOSE As Boolean
Private mF020_CHOOSE As Boolean
Private OldF101_NO As String
Private mDOC_STATUS As String

Private sPART_REQ_COUNT As String
Private lCLICKED_TAB As Long
Private OLD_lCLICKED_TAB As Long

Private mOld_Doc_no As String

'07/04/2548
Private m602_VAT_TYPE As String
'07/04/2548
Private mLAST_PRICE() As String
Private mLAST_PRICE_NOVAT() As String
Private mLAST_PRICE_ROW_COUNT As Long

Private mServiceOption As String
Private mMsgCommit As String

Public Property Set gArrayF104_Right(pArray As CgrdArray)
   On Error GoTo ErrHandle
   Set mcArrayF104_Right = pArray

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_gArrayF104_Right")
   Err.Raise gErrhandler.LastErrNo, "PropSet_gArrayF104_Right", gErrhandler.LastErrMsg
End Property

Public Function Validate_Date_MaskEd_No_Return_Error(ByVal MskEd As MaskEdBox, ByVal pCaption As String, Optional ByVal isRequire As Boolean = True) As Boolean
   On Error GoTo ErrHandle
   Dim lYear As Long, lMonth As Long, lDay As Long
   Dim pData As String

   Validate_Date_MaskEd_No_Return_Error = False

   If Not isRequire Then
      If Trim$(MskEd.Text) = gConstMskDate Then Validate_Date_MaskEd_No_Return_Error = True: GoTo BEFORE_EXIT
   Else
      If Trim$(MskEd.Text) = gConstMskDate Then
         GoTo BEFORE_EXIT
      End If
   End If

   pData = Trim$(MskEd.Text)
   If InStr(pData, "_") <> 0 Then
      GoTo BEFORE_EXIT
   End If

   lYear = val(Right$(pData, 4))
   lMonth = val(Mid(pData, 4, 2))
   lDay = val(Left$(pData, 2))

   If val(lDay) > 31 Or val(lMonth) > 12 Or val(lYear) < val(gConstYearLimit) Then
      GoTo BEFORE_EXIT
   End If

   pData = Format$(lDay, "00") & "/" & Format$(lMonth, "00") & "/" & Format$(lYear - 543, "0000")

   If Not Validate_Date(pData) Then
      GoTo BEFORE_EXIT
   End If

   Validate_Date_MaskEd_No_Return_Error = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date_MaskEd_No_Return_Error")
   Err.Raise gErrhandler.LastErrNo, "Validate_Date_MaskEd", gErrhandler.LastErrMsg
End Function

Private Sub AddItem()
   On Error GoTo ErrHandle

   cboDay.AddItem (gExpectDate.WorkingName)
   cboDay.AddItem (gExpectDate.NonWorkingName)

   cboProcureType.AddItem (gFlagForRepair.RepairName)
   cboProcureType.AddItem ("ขอจัดซื้อเพื่อเป็น Stock เข้าคลัง")
   cboProcureType.AddItem ("ขอจัดซื้อเพื่อเป็น Stock เข้าโรงงาน")
   cboProcureType.AddItem (gFlagForRepair.PrivateName)
   
   Combo2(0).AddItem (gCommittee_res.Chairman_Name)
   Combo2(0).AddItem (gCommittee_res.OPERATE_NAME)
   Combo2(1).AddItem (gCommittee_res.Committee_Name)
   Combo2(2).AddItem (gCommittee_res.Committee_Name)
   
   cboVAT.AddItem ("อยู่ในระบบ VAT ราคารวม VAT")   'V
   cboVAT.AddItem ("อยู่ในระบบ VAT ราคาไม่รวม VAT")   'E
   cboVAT.AddItem ("ไม่อยู่ในระบบ VAT")   'N
   
   cboModule.AddItem (gModulePrice.PriceName)
   cboModule.AddItem (gModulePrice.PriceAndQualityName)
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItem")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function LoadCboProcureMethod(cbo As ComboBox, ByRef outArray As CgrdArray, Optional pServiceOption As String = "", Optional pProcureMethod As String = "", Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim MArray As CgrdArray
   Dim pData() As String
   Set MArray = New CgrdArray
   Call MArray.init(COL_CBO_PROCURE_METHOD.C_COUNT)
   Call cbo.Clear

   Set outArray = New CgrdArray
   Call outArray.init(COL_CBO_PROCURE_METHOD.C_COUNT)
   outArray.Clear

   LoadCboProcureMethod = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", pServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PROCURE_METHOD", pProcureMethod) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E6_LstProcureMethod", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode, , , isShowMsg) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSASc, rcode, row_count))

   Set cls = New clsPipeData
   Call cls.init(gSASc, ColumnPipe, RowCount, COL_CBO_PROCURE_METHOD.C_COUNT, rcode)
   Call cls.SetValue(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD, "PROCURE_METHOD")
   Call cls.SetValue(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC, "PROCURE_METHOD_DESC")

   For i = 1 To RowCount
      ReDim pData(COL_CBO_PROCURE_METHOD.C_COUNT) As String
      pData(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC) = cls.GetValue(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC)
      pData(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD) = cls.GetValue(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD)

      cbo.AddItem pData(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC)
      MArray.Add pData
   Next i

   'Call CloneMarray(mArray, outArray)
   Set outArray = MArray
   LoadCboProcureMethod = True

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboProcureMethod")
   Err.Raise gErrhandler.LastErrNo, "LoadCboProcureMethod", gErrhandler.LastErrMsg
End Function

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

Private Function CheckComboDuplicateName(ByVal Name1 As String, _
   ByVal Name2 As String, _
   Optional ByVal Name3 As String, _
   Optional ByVal Name4 As String, _
   Optional ByVal TabText As String, _
   Optional ByRef IndexDupli) As Boolean
   On Error GoTo ErrHandle
   Dim Dupicated As Boolean

   CheckComboDuplicateName = False

   IndexDupli = 0

   If Trim$(Name1) <> "" Then
      If Trim$(Name1) = Trim$(Name2) Then
         Dupicated = True
         IndexDupli = 2
      End If
      
      If Trim$(Name3) <> "" Then
         If Trim$(Name1) = Trim$(Name3) Then
            Dupicated = True
            IndexDupli = 3
         End If
      End If
   
      If Trim$(Name4) <> "" Then
         If Trim$(Name1) = Trim$(Name4) Then
            Dupicated = True
            IndexDupli = 4
         End If
      End If
   End If
   
   If Trim$(Name2) <> "" Then
      If Trim$(Name3) <> "" Then
         If Trim$(Name2) = Trim$(Name3) Then
            Dupicated = True
            IndexDupli = 3
         End If
      End If
      
      If Trim$(Name4) <> "" Then
         If Trim$(Name2) = Trim$(Name4) Then
            Dupicated = True
            IndexDupli = 4
         End If
      End If
   End If
   
   If Trim$(Name3) <> "" Then
      If Trim$(Name3) = Trim$(Name4) Then
         Dupicated = True
         IndexDupli = 4
      End If
   End If
   
   If Dupicated Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, TabText), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   CheckComboDuplicateName = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDuplicateName")
   Err.Raise gErrhandler.LastErrNo, "CheckDuplicateName", gErrhandler.LastErrMsg
End Function

Private Function CheckStockF101() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   CheckStockF101 = False
   
   strServiceName = "E6_CheckStockF101"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "F101_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_ID", mCArray(GrdEX1.row, CONST_EX1_PART_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , , True, True) Then
      GoTo BEFORE_EXIT
   End If
   
   CheckStockF101 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CheckStockF101")
   Err.Raise gErrhandler.LastErrNo, "CheckStockF101", gErrhandler.LastErrMsg
End Function

Private Sub ChkAccStatus()
   On Error GoTo ErrHandle
   Dim cmdReqReservedEnable As Boolean
   
   If mDOC_STATUS = gSTATUS_OK Then
      cboVAT.Enabled = False
      txtVAT.Enabled = False
      cboModule.Enabled = False
   End If
   
   
   If (mAccImplementFlag And gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code) Then
      Select Case mReqStatus
         Case REQ_STATUS_REQUEST ', REQ_STATUS_QUOTATION ย้ายไปส่วน ไม่สามารถยกเกินกันเงินได้..
            cmdReqReservedEnable = (mReqBgStep = "N" And mDOC_STATUS = "N")
            cmdReqReserved.Visible = IIf(gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code, True, False)
            cmdReqReserved.Enabled = cBoolTag(cmdReqReserved.tag) And cmdReqReservedEnable
            cmdCancelReqReserved.Visible = False
            cmdCancelReqReserved.Enabled = False
         Case REQ_STATUS_REQUEST_RESERVE
            cmdReqReserved.Visible = False
            cmdReqReserved.Enabled = False
            cmdCancelReqReserved.Visible = True
            cmdCancelReqReserved.Enabled = cBoolTag(cmdCancelReqReserved.tag)
         Case REQ_STATUS_OPEN, REQ_STATUS_OVERORG   ' ก่อนส่งกันงบฯ
            cmdReqReserved.Visible = IIf(gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code, True, False)
            cmdReqReserved.Enabled = False
            cmdCancelReqReserved.Visible = False
            cmdCancelReqReserved.Enabled = False
         Case REQ_STATUS_QUOTATION
            cmdReqReservedEnable = (mReqBgStep = "Y")
            cmdReqReserved.Visible = cmdReqReservedEnable And IIf(gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code, True, False)
            cmdReqReserved.Enabled = cmdReqReservedEnable And cBoolTag(cmdReqReserved.tag)
            cmdCancelReqReserved.Visible = Not cmdReqReservedEnable
            cmdCancelReqReserved.Enabled = Not cmdReqReservedEnable
         Case REQ_STATUS_RESERVED, REQ_STATUS_APPROVE, REQ_STATUS_CLOSE, REQ_STATUS_REQUEST_SPEND, REQ_STATUS_SPENT ' หลังส่งกันงบฯ
            cmdReqReserved.Visible = False
            cmdReqReserved.Enabled = False
            cmdCancelReqReserved.Visible = True
            cmdCancelReqReserved.Enabled = False
         Case Else
            cmdReqReserved.Visible = False
            cmdReqReserved.Enabled = False
            cmdCancelReqReserved.Visible = False
            cmdCancelReqReserved.Enabled = False
      End Select

   Else
      cmdReqReserved.Visible = False
      cmdReqReserved.Enabled = False
      cmdCancelReqReserved.Visible = False
      cmdCancelReqReserved.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkAccStatus")
   Err.Raise gErrhandler.LastErrNo, "ChkAccStatus", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(ByRef sCode As Long)
   On Error GoTo ErrHandle
   Dim obj As control
   
   If sCode = 3 Then 'clear detail only
      txtMake_code.Text = ""
      txtMake_name.Text = ""
      txtPart_no.Text = ""
      txtPart_name.Text = ""
      txtAmount.Text = ""
      txtQuotation.Text = ""
      txtSumQuotationPrice.Text = ""
      txtTotQuotationPrice.Text = ""
      txtTOT_AMOUNT_NOVAT.Text = ""
      txtTOT_AMOUNT_NOVAT2.Text = ""
   ElseIf sCode = 4 Then
      SmartTextBox1.Text = ""
      SmartTextBox2.Text = ""
      SmartTextBox3.Text = ""
      SmartTextBox4.Text = ""
      SmartTextBox5.Text = ""
      SmartTextBox6.Text = ""
  Else
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If sCode = 0 Then
               obj.Text = ""
            ElseIf sCode = 1 Then
               If obj.Name <> "txtf101_no" Then
                  obj.Text = ""
               End If
               
            End If
         End If
         If (TypeOf obj Is ComboSelect) Then
            obj.listindex = -1
            obj.TextClear
         End If
         If (TypeOf obj Is MaskEdBox) Then
            If obj.Text <> gConstMskDate Then
               If obj.Mask = gConstMachineMask9 Then
                  obj.Text = gConstMachineFormat9
               ElseIf obj.Mask = gConstMachineMask8 Then
                  obj.Text = gConstMachineFormat8
               Else
                  obj.Text = gConstMskDate
               End If
            End If
         End If
         If (TypeOf obj Is ComboSelect) Then
            obj.listindex = -1
         End If
         If (TypeOf obj Is CheckBox) Then
            obj.value = vbUnchecked
         End If
      Next
      lblReqStatus.Caption = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Delete_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sDataThai As String
   Dim sF101_ID As String
   Dim sPart_req_id As String
   Dim mServiceName As String
   Dim lngRowCount As Long
   Delete_ToDB = False

   sF101_ID = mStack.F101_ID

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_ID", sF101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_DelF101", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Delete(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub EditData()
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim GridRow As Long
   Dim pData(CONST_EX1_COL_COUNT) As String
   Dim Errcode As Long

   mTot_quotation_price = ""
   If Trim$(txtQuotation.Text) <> "" Then
      pData(CONST_EX1_QUOTATION_PRICE) = Format_Number(Trim$(txtQuotation.Text), 2, True)
   Else
      pData(CONST_EX1_QUOTATION_PRICE) = ""
   End If
   pData(CONST_EX1_QUANTITY_NEW) = Format_Number(Trim$(txtAmount.Text), 0, True)
   If pData(CONST_EX1_QUOTATION_PRICE) <> "" Then
      pData(CONST_EX1_TOT_QUOTATION_PRICE) = Format_Number(val(Format_Number(Trim$(pData(CONST_EX1_QUOTATION_PRICE)), 2, False)) * val(Format_Number(Trim$(pData(CONST_EX1_QUANTITY_NEW)), 0, False)), 2, True)
   Else
      pData(CONST_EX1_TOT_QUOTATION_PRICE) = ""
   End If

   iRow = GrdEX1.row
   mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_QUOTATION_PRICE) = pData(CONST_EX1_QUOTATION_PRICE)
   mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_TOT_QUOTATION_PRICE) = pData(CONST_EX1_TOT_QUOTATION_PRICE)
   
   mCGridEx.RefreshRowIndex (iRow)
   
   For GridRow = 1 To mCArray.ItemCount
      mTot_quotation_price = Format_Number(val(Format_Number(Trim$(mTot_quotation_price), 2, False)) + val(Format_Number(Trim$(mCArray.data(GrdEX1.RowIndex(GridRow), CONST_EX1_TOT_QUOTATION_PRICE)), 2, False)), 2, True)
   Next
   txtTotQuotationPrice.Text = mTot_quotation_price
   
   If cboVAT.listindex = 0 Then
      txtTotQuotationPrice.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
      txtTOT_AMOUNT_NOVAT.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
   ElseIf cboVAT.listindex = 1 Then
      txtTotQuotationPrice.Text = Format_Number(CDbl_EX(mTot_quotation_price) + ((CDbl_EX(mTot_quotation_price) * CDbl_EX(Trim$(txtVAT.Text))) / 100), 2, True)
      txtTOT_AMOUNT_NOVAT.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
   ElseIf cboVAT.listindex = 2 Then
      txtTotQuotationPrice.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
      txtTOT_AMOUNT_NOVAT.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
  
End Sub

Private Function EditData_Ex2(Index As Integer) As Boolean
   On Error GoTo ErrHandle

   Dim iRow As Long
   Dim GridRow As Long
   Dim pData(CONST_EX2_COL_COUNT) As String
   Dim Errcode As Long
   Dim i As Long
   Dim iRowNow As Long
   Dim iRowCountOld As Long
   Dim iRow2 As Long
   Dim OLD_NO As String
   Dim OLD_QUANTITY As String
   Dim OLD_UNIT As String
   Dim OLD_DESPRIPTION As String
   Dim OLD_PRICE As String
   Dim OLD_TOT_PRICE As String
   Dim OLD_FLAG_FOR_DEL As String

   EditData_Ex2 = False

   If Index = 0 Then
   
      iRow2 = GrdEX2.row
      If GrdEX2.ItemCount > 0 Then
         For i = 1 To GrdEX2.ItemCount
            If i <> iRow2 Then
               If Len(Trim$(mCArray2(i, CONST_EX2_DOH_NO))) > 0 Then
                  If Trim$(mCArray2(i, CONST_EX2_DOH_NO)) & Trim$(mCArray2(i, CONST_EX2_DESPRIPTION)) = Trim$(MskDoh_id.Text) & Trim$(SmartTextBox1.Text) Then
                     Call MsgBox(GetMsg(Duplicate_Data, "รายละเอียดรายการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION)
                     GoTo BEFORE_EXIT
                  End If
               Else
                   If Trim$(mCArray2(i, CONST_EX2_DESPRIPTION)) = Trim$(SmartTextBox1.Text) Then
                     Call MsgBox(GetMsg(Duplicate_Data, "รายละเอียดรายการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION)
                     GoTo BEFORE_EXIT
                  End If
               End If
               
            End If
         Next i
      End If
   
      mTot_quotation_price_ex2 = ""
      If Trim$(SmartTextBox4.Text) <> "" Then
         pData(CONST_EX2_PRICE) = Format_Number(Trim$(SmartTextBox4.Text), 2, True)
      Else
         pData(CONST_EX2_PRICE) = ""
      End If
      
      If Trim$(SmartTextBox1.Text) <> "" Then
         pData(CONST_EX2_DESPRIPTION) = Trim$(SmartTextBox1.Text)
      Else
         pData(CONST_EX2_DESPRIPTION) = ""
      End If
      
      If Trim$(SmartTextBox3.Text) <> "" Then
         pData(CONST_EX2_UNIT) = Trim$(SmartTextBox3.Text)
      Else
         pData(CONST_EX2_UNIT) = ""
      End If
      pData(CONST_EX2_QUANTITY) = Format_Number(Trim$(SmartTextBox2.Text), 0, True)
      If pData(CONST_EX2_PRICE) <> "" Then
         pData(CONST_EX2_TOT_PRICE) = Format_Number(val(Format_Number(Trim$(pData(CONST_EX2_PRICE)), 2, False)) * val(Format_Number(Trim$(pData(CONST_EX2_QUANTITY)), 0, False)), 2, True)
      Else
         pData(CONST_EX2_TOT_PRICE) = ""
      End If
   
      iRow = GrdEX2.row
      
      mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_UNIT) = pData(CONST_EX2_UNIT)
      mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_QUANTITY) = pData(CONST_EX2_QUANTITY)
      mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_PRICE) = pData(CONST_EX2_PRICE)
      mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_TOT_PRICE) = pData(CONST_EX2_TOT_PRICE)
      mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_DESPRIPTION) = pData(CONST_EX2_DESPRIPTION)
      mCGridEx2.RefreshRowIndex (iRow)
   
      For GridRow = 1 To mCArray2.ItemCount
         mTot_quotation_price_ex2 = Format_Number(val(Format_Number(Trim$(mTot_quotation_price_ex2), 2, False)) + val(Format_Number(Trim$(mCArray2.data(GrdEX2.RowIndex(GridRow), CONST_EX2_TOT_PRICE)), 2, False)), 2, True)
      Next
      
      If cboVAT.listindex = 0 Then
         SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
      ElseIf cboVAT.listindex = 1 Then
         SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2) + ((CDbl_EX(mTot_quotation_price_ex2) * CDbl_EX(Trim$(txtVAT.Text))) / 100), 2, True)
         txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
      ElseIf cboVAT.listindex = 2 Then
         SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
      End If
   
   ElseIf Index = 1 Then
      If GrdEX2.ItemCount > 0 Then
         For i = 1 To GrdEX2.ItemCount
            If Trim$(mCArray2(i, CONST_EX2_DESPRIPTION)) = Trim$(SmartTextBox1.Text) Then
               Call MsgBox(GetMsg(Duplicate_Data, "รายละเอียดพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         Next i
      End If
      
      If ((GrdEX2.row <> GrdEX2.ItemCount) And (GrdEX2.ItemCount <> 0)) Then
         
         iRowNow = GrdEX2.row
         iRowCountOld = GrdEX2.ItemCount
         OLD_NO = mCArray2.data(iRowCountOld, CONST_EX2_SEQ)
         OLD_QUANTITY = mCArray2.data(iRowCountOld, CONST_EX2_QUANTITY)
         OLD_UNIT = mCArray2.data(iRowCountOld, CONST_EX2_UNIT)
         OLD_DESPRIPTION = mCArray2.data(iRowCountOld, CONST_EX2_DESPRIPTION)
         OLD_PRICE = mCArray2.data(iRowCountOld, CONST_EX2_PRICE)
         OLD_TOT_PRICE = mCArray2.data(iRowCountOld, CONST_EX2_TOT_PRICE)
         OLD_FLAG_FOR_DEL = mCArray2.data(iRowCountOld, CONST_EX2_FLAG_FOR_DEL)
                  
         For i = iRowCountOld To (iRowNow + 1) Step -1
            mCArray2.data(i, CONST_EX2_QUANTITY) = mCArray2.data(i - 1, CONST_EX2_QUANTITY)
            mCArray2.data(i, CONST_EX2_UNIT) = mCArray2.data(i - 1, CONST_EX2_UNIT)
            mCArray2.data(i, CONST_EX2_DESPRIPTION) = mCArray2.data(i - 1, CONST_EX2_DESPRIPTION)
            mCArray2.data(i, CONST_EX2_PRICE) = mCArray2.data(i - 1, CONST_EX2_PRICE)
            mCArray2.data(i, CONST_EX2_TOT_PRICE) = mCArray2.data(i - 1, CONST_EX2_TOT_PRICE)
            mCArray2.data(i, CONST_EX2_FLAG_FOR_DEL) = mCArray2.data(i - 1, CONST_EX2_FLAG_FOR_DEL)
         Next i
         
         mCArray2.data(iRowNow + 1, CONST_EX2_SEQ) = iRowNow + 1
         mCArray2.data(iRowNow + 1, CONST_EX2_QUANTITY) = Trim$(SmartTextBox2.Text)
         mCArray2.data(iRowNow + 1, CONST_EX2_UNIT) = Trim$(SmartTextBox3.Text)
         mCArray2.data(iRowNow + 1, CONST_EX2_DESPRIPTION) = Trim$(SmartTextBox1.Text)
         mCArray2.data(iRowNow + 1, CONST_EX2_PRICE) = Trim$(SmartTextBox4.Text)
         mCArray2.data(iRowNow + 1, CONST_EX2_TOT_PRICE) = Trim$(SmartTextBox5.Text)
         mCArray2.data(iRowNow + 1, CONST_EX2_FLAG_FOR_DEL) = gFlagForDelete.Delete
                  
         mTot_quotation_price_ex2 = ""
         pData(CONST_EX2_SEQ) = CStr(CLng(OLD_NO) + 1)
         pData(CONST_EX2_QUANTITY) = OLD_QUANTITY
         pData(CONST_EX2_UNIT) = OLD_UNIT
         pData(CONST_EX2_DESPRIPTION) = OLD_DESPRIPTION
         pData(CONST_EX2_PRICE) = OLD_PRICE
         pData(CONST_EX2_TOT_PRICE) = OLD_TOT_PRICE
         pData(CONST_EX2_FLAG_FOR_DEL) = OLD_FLAG_FOR_DEL
         mCArray2.Add pData
         mCGridEx2.Rebind
         GrdEX2.row = (iRowNow + 1)
         mCGridEx2.RefreshRowIndex (GrdEX2.row)
         For GridRow = 1 To GrdEX2.ItemCount
            mTot_quotation_price_ex2 = Format_Number(val(Format_Number(Trim$(mTot_quotation_price_ex2), 2, False)) + val(Format_Number(Trim$(mCArray2.data(GrdEX2.RowIndex(GridRow), CONST_EX2_TOT_PRICE)), 2, False)), 2, True)
         Next
         
         If cboVAT.listindex = 0 Then
            SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
            txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         ElseIf cboVAT.listindex = 1 Then
            SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2) + ((CDbl_EX(mTot_quotation_price_ex2) * CDbl_EX(Trim$(txtVAT.Text))) / 100), 2, True)
            txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         ElseIf cboVAT.listindex = 2 Then
            SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
            txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         End If
      Else
         mTot_quotation_price_ex2 = ""
         pData(CONST_EX2_SEQ) = GrdEX2.ItemCount + 1
         pData(CONST_EX2_QUANTITY) = Trim$(SmartTextBox2.Text)
         pData(CONST_EX2_UNIT) = Trim$(SmartTextBox3.Text)
         pData(CONST_EX2_DESPRIPTION) = Trim$(SmartTextBox1.Text)
         pData(CONST_EX2_PRICE) = Trim$(SmartTextBox4.Text)
         pData(CONST_EX2_TOT_PRICE) = Trim$(SmartTextBox5.Text)
         pData(CONST_EX2_FLAG_FOR_DEL) = gFlagForDelete.Delete
         
         mCArray2.Add pData
         mCGridEx2.Rebind
         GrdEX2.row = GrdEX2.ItemCount
         mCGridEx2.RefreshRowIndex (GrdEX2.row)
         For GridRow = 1 To GrdEX2.ItemCount
            mTot_quotation_price_ex2 = Format_Number(val(Format_Number(Trim$(mTot_quotation_price_ex2), 2, False)) + val(Format_Number(Trim$(mCArray2.data(GrdEX2.RowIndex(GridRow), CONST_EX2_TOT_PRICE)), 2, False)), 2, True)
         Next
         
         If cboVAT.listindex = 0 Then
            SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
            txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         ElseIf cboVAT.listindex = 1 Then
            SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2) + ((CDbl_EX(mTot_quotation_price_ex2) * CDbl_EX(Trim$(txtVAT.Text))) / 100), 2, True)
            txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         ElseIf cboVAT.listindex = 2 Then
            SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
            txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         End If
      End If
   End If
   
   EditData_Ex2 = True
  
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData_Ex2")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub ForeverLocked()
   On Error GoTo ErrHandle

   txtUserCreate.Locked = True
   txtDateCreate.Locked = True
   txtUserModify.Locked = True
   txtDateModify.Locked = True
   txtPart_no.Locked = True
   txtPart_name.Locked = True
   txtAmount.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   Err.Raise gErrhandler.LastErrNo, "ForeverLocked", gErrhandler.LastErrMsg
End Sub

Private Function GetDate(ByVal str_Date As String) As String
   On Error GoTo ErrHandle

   If str_Date = "" Then
      GetDate = gConstMskDate
   Else
      GetDate = str_Date
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDate")
   Err.Raise gErrhandler.LastErrNo, "GetDate", gErrhandler.LastErrMsg
End Function

Private Function Get_Vat() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim sVAT_DATE As String
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgDetail As String

   Get_Vat = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDate(0).Text) <> gConstMskDate Then
   
      If Not Validate_Date(mskDate(0).Text, True, , Label11.Caption, , False) Then
         GoTo BEFORE_EXIT
      End If
        
      sVAT_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
   Else
      sVAT_DATE = ""
   End If
   
   If sVAT_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "VAT_DATE", sVAT_DATE) Then GoTo BEFORE_EXIT
   End If
   
   '###################################  CALL SERVICE  ####################################'
   If Not CallService(gSASc, "E6_GetVat", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   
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
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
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
   If Trim$(txtVAT.Text) = "" Or Trim$(txtVAT.Text) = "0" Then
      txtVAT.Text = gSASc.SASDGetValue(rcode, "VAT_RATE")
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

Private Sub InitGridEx1()
   On Error GoTo ErrHandle
   Dim m_GXColumns() As GXColumn
   Dim m_ColCount As Long
   Dim m_TotWidth As Long

   Call Grid_Init_Default(GrdEX1, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซื้อครั้งหลังสุด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อครั้งหลังสุด", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ(รวม)", 2, jgexAlignRight)
   m_TotWidth = 17

   Call CrateGrid(GrdEX1, m_GXColumns, m_TotWidth)
   Call mCArray.init(CONST_EX1_COL_COUNT)
   Call mCGridEx.InitObject(GrdEX1, mCArray, , False)

   mCGridEx.ColumnFormat(CONST_EX1_SEQ + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_EX1_QUANTITY_NEW) = cfNone
   mCGridEx.ColumnFormat(CONST_EX1_UNIT_SHORT_NAME) = cfNone
   mCGridEx.ColumnFormat(CONST_EX1_PART_CODE) = cfNone
   mCGridEx.ColumnFormat(CONST_EX1_PART_NAME) = cfNone
   mCGridEx.ColumnFormat(CONST_EX1_LAST_PRICE_DATE) = cfNone
   mCGridEx.ColumnFormat(CONST_EX1_LAST_PRICE) = cfNone
   mCGridEx.ColumnFormat(CONST_EX1_QUOTATION_PRICE) = cfNone
   mCGridEx.ColumnFormat(CONST_EX1_TOT_QUOTATION_PRICE) = cfNone
   mCGridEx.ColumnFormat(CONST_EX1_LAST_PRICE_NOVAT) = cfNone

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridEx1")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGridEx2()
   On Error GoTo ErrHandle
   Dim m_GXColumns() As GXColumn
   Dim m_ColCount As Long
   Dim m_TotWidth As Long

   Call Grid_Init_Default(GrdEX2, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการซ่อม", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ(รวม)", 5, jgexAlignRight)
   m_TotWidth = 32

   Call CrateGrid(GrdEX2, m_GXColumns, m_TotWidth)
   Call mCArray2.init(CONST_EX2_COL_COUNT)
   Call mCGridEx2.InitObject(GrdEX2, mCArray2, , False)

   mCGridEx2.ColumnFormat(CONST_EX2_SEQ + 1) = cfNone
   mCGridEx2.ColumnFormat(CONST_EX2_QUANTITY) = cfNone
   mCGridEx2.ColumnFormat(CONST_EX2_UNIT) = cfNone
   mCGridEx2.ColumnFormat(CONST_EX2_DOH_NO) = cfNone
   mCGridEx2.ColumnFormat(CONST_EX2_DESPRIPTION) = cfNone
   mCGridEx2.ColumnFormat(CONST_EX2_PRICE) = cfNone
   mCGridEx2.ColumnFormat(CONST_EX2_TOT_PRICE) = cfNone

   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = True
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridEx2")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitTabByIndex(ByVal idx As Long)
On Error GoTo ErrHandle

   SmartTab1(idx).FocusLineWidth = 40
   SmartTab1(idx).FixWidth = False
   SmartTab1(idx).AddMenu ("จัดซื้อ/จัดจ้าง")
   SmartTab1(idx).AddMenu ("ผู้ลงนาม")
   SmartTab1(idx).AddMenu ("หมายเหตุ")
   SmartTab1(idx).AddMenu ("คณะกรรมการตรวจรับพัสดุ")
   SmartTab1(idx).AddMenu ("คณะกรรมการประเมินฯ")
   SmartTab1(idx).AddMenu ("จนท. รับซองฯ")
'   If Idx = 0 Then
'      SmartTab1(Idx).AddMenu ("คณะกรรมการเปิดซองฯ")
'   Else
      SmartTab1(idx).AddMenu ("คณะกรรมการพิจารณาฯ")
'   End If
   SmartTab1(idx).ShowMenu
   SmartTab1(idx).Selected(TAB_MAIN) = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitTabByIndex")
   Err.Raise gErrhandler.LastErrNo, "InitTabByIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetShowCurrentTab(ByVal idx As Long)
   If idx = 0 Then
      SmartTab1(0).Left = 120
      SmartTab1(0).Top = 1160
      SmartTab1(0).Visible = True
      SmartTab1(1).Visible = False
   Else
      SmartTab1(1).Left = 120
      SmartTab1(1).Top = 1190
      SmartTab1(1).Visible = True
      SmartTab1(0).Visible = False
   End If
End Sub

Private Sub SetClickAllTab(ByVal idxTab As Long)
   SmartTab1(0).Click_Tab idxTab
   SmartTab1(1).Click_Tab idxTab
End Sub

Private Sub SetSelectedAllTab(ByVal idx As Long, ByVal bSelected As Boolean)
   SmartTab1(0).Selected(idx) = bSelected
   SmartTab1(1).Selected(idx) = bSelected
End Sub

Private Function InitTab()
   On Error GoTo ErrHandle

   InitTabByIndex (0)
   InitTabByIndex (1)
   
   SmartTab1(0).Visible = False
   SmartTab1(1).Visible = True
   mCurTab = 0
   Call SetShowCurrentTab(mCurTab)
   
   
   Frame7(0).BackColor = COLOR_TAB_PANEL
   Frame2.BackColor = COLOR_TAB_PANEL
   Frame3.BackColor = COLOR_TAB_PANEL
   Frame4.BackColor = COLOR_TAB_PANEL
   Frame5.BackColor = COLOR_TAB_PANEL
   Frame6.BackColor = COLOR_TAB_PANEL
   Frame8.BackColor = COLOR_TAB_PANEL
   Frame9.BackColor = COLOR_TAB_PANEL
   Frame10.BackColor = COLOR_TAB_PANEL
   Frame11.BackColor = COLOR_TAB_PANEL
   fraLongName.BackColor = COLOR_TAB_PANEL
   FrameREMARK.BackColor = COLOR_TAB_PANEL
   
   chkRegBgStep.BackColor = COLOR_TAB_PANEL
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitTab")
   Err.Raise gErrhandler.LastErrNo, "InitTab", gErrhandler.LastErrMsg
End Function

Private Function EncodeProcureMethod(Index As Integer) As String
On Error GoTo ErrHandle
   If mCArrayProcureMethod Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArrayProcureMethod.ItemCount > 0 Then
      EncodeProcureMethod = mCArrayProcureMethod((Index + 1), COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeProcureMethod")
   Err.Raise gErrhandler.LastErrNo, "EncodeProcureMethod", gErrhandler.LastErrMsg
End Function


Private Function Insert_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sF101_NO As String
   Dim sF101_Date As String
   Dim sDOH_ID As String
   Dim sPart_req_id As String
   Dim sF020_id As String
   Dim sSERVICE_PRIVATE_ID As String
   Dim sSeqNo As String
   Dim sDohNo As String
   Dim sUNIT_ID As String
   Dim sPART_ID As String
   Dim sPart_code As String
   Dim sQuantity_new As String
   Dim sLAST_PRICE_DATE As String
   Dim sLast_price As String
   Dim sQuotation_price As String
   Dim sDESCRIPTION As String
   Dim sUNIT As String
   Dim sQUANTITY As String
   Dim sAvailable  As String
   Dim sPrice As String
   Dim sSubject As String
   Dim sInform As String
   Dim sReason As String
   Dim strProcureMethod As String
   Dim sREQ_TYPE As String
   Dim sProcure_type As String
   Dim sProcure_method As String
   Dim sProcure_reason As String
   Dim sExpectprice As String
   Dim sFinishdate As String
   Dim sExpectDateType As String
   Dim sCommittee1_name As String
   Dim sCommittee1_pos As String
   Dim sCommittee1_res As String
   Dim sCommittee2_name As String
   Dim sCommittee2_pos As String
   Dim sCommittee2_res As String
   Dim sCommittee3_name As String
   Dim sCommittee3_pos As String
   Dim sCommittee3_res As String
   
   Dim sCommittee4_name As String
   Dim sCommittee4_pos As String
   Dim sCommittee5_name As String
   Dim sCommittee5_pos As String
   Dim sCommittee6_name As String
   Dim sCommittee6_pos As String
   Dim sCommittee7_name As String
   Dim sCommittee7_pos As String
   Dim sCommittee8_name As String
   Dim sCommittee8_pos As String
   Dim sCommittee9_name As String
   Dim sCommittee9_pos As String
   
   Dim sTot_List As String
   Dim sTot_price As String
   Dim sPART_ORDER As String
   Dim i As Long, j As Long, lngRowCount As Long
   Dim mServiceName As String
   Dim pMsg As String
   Dim pMsgThai As String
   Dim strTEMP As String
   Dim strNOVAT As String
   Dim sLast_price_novat As String

   Dim proposeDate As String
   Dim controlBudgetDate As String
   Dim auditName As String
   Dim auditPos As String
   Dim auditDate As String
   Dim approveDate As String
   
   Dim regBgStr As String
   Dim arrPrivateService_ID() As String
   Dim arrDOH_ID() As String
   Insert_ToDB = False

   sF101_NO = Trim$(txtf101_no.Text)
   sSubject = Trim$(txtSubject.Text)
   sF101_Date = Trim$(mskDate(0).Text)
   sInform = Trim$(txtInform.Text)
   sReason = Trim$(txtReason.Text)
   strProcureMethod = EncodeProcureMethod(cboProcureMethod.listindex)
   
   If Trim$(txtProcureReason.Text) <> "" Then
      sProcure_reason = Trim$(txtProcureReason.Text)
   End If
   If Trim$(txtExpectPrice.Text) <> "" Then
      sExpectprice = Format_Number(Trim$(txtExpectPrice.Text), 2, False)
   Else
      sExpectprice = Trim$(txtExpectPrice.Text)
   End If
   sFinishdate = Trim$(txtFinishDate.Text)
   sCommittee1_name = Trim$(cboCommitName1.Text)
   sCommittee1_pos = Trim$(txtCommitPosition1.Text)
   
   If Trim$(cboCommitName2.Text) <> "" Then
      sCommittee2_name = Trim$(cboCommitName2.Text)
      sCommittee2_pos = Trim$(txtCommitPosition2.Text)
   End If
   If Trim$(cboCommitName3.Text) <> "" Then
      sCommittee3_name = Trim$(cboCommitName3.Text)
      sCommittee3_pos = Trim$(txtCommitPosition3.Text)
   End If

   If Trim$(cboCommitName4.Text) <> "" Then
      sCommittee4_name = Trim$(cboCommitName4.Text)
      sCommittee4_pos = Trim$(txtCommitPosition4.Text)
   End If
   If Trim$(cboCommitName5.Text) <> "" Then
      sCommittee5_name = Trim$(cboCommitName5.Text)
      sCommittee5_pos = Trim$(txtCommitPosition5.Text)
   End If
   If Trim$(cboCommitName6.Text) <> "" Then
      sCommittee6_name = Trim$(cboCommitName6.Text)
      sCommittee6_pos = Trim$(txtCommitPosition6.Text)
   End If
   If Trim$(cboCommitName7.Text) <> "" Then
      sCommittee7_name = Trim$(cboCommitName7.Text)
      sCommittee7_pos = Trim$(txtCommitPosition7.Text)
   End If
   If Trim$(cboCommitName8.Text) <> "" Then
      sCommittee8_name = Trim$(cboCommitName8.Text)
      sCommittee8_pos = Trim$(txtCommitPosition8.Text)
   End If
   If Trim$(cboCommitName9.Text) <> "" Then
      sCommittee9_name = Trim$(cboCommitName9.Text)
      sCommittee9_pos = Trim$(txtCommitPosition9.Text)
   End If

   auditName = Trim$(cboAuditName.Text)
   auditPos = Trim$(txtAuditPos.Text)

   If mskDate(CONST_PROPOSE_DATE).Text <> gConstMskDate Then
      proposeDate = mskDate(CONST_PROPOSE_DATE).Text
   End If
   If mskDate(CONST_CTRL_BUDGET_DATE).Text <> gConstMskDate Then
      controlBudgetDate = mskDate(CONST_CTRL_BUDGET_DATE).Text
   End If
   If mskDate(CONST_AUDIT_DATE).Text <> gConstMskDate Then
      auditDate = mskDate(CONST_AUDIT_DATE).Text
   End If
   If mskDate(CONST_APPROVE_DATE).Text <> gConstMskDate Then
      approveDate = mskDate(CONST_APPROVE_DATE).Text
   End If

   'regBgStr = IIf(chkRegBgStep.value = vbChecked , "Y", "N")
   regBgStr = IIf(GetReqBgStep() = True, "Y", "N")

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "VAT_TYPE", Trim$(m602_VAT_TYPE)) Then GoTo BEFORE_EXIT
   If Trim$(txtVAT.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "VAT_RATE", Trim$(txtVAT.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "PROPOSE_NAME", Trim$(cboProposeName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PROPOSE_POS", Trim$(txtProposePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CONTROL_BUDGET_NAME", Trim$(cboControlBudgetName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CONTROL_BUDGET_POS", Trim$(txtControlBudgetPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_POS", Trim$(txtApprovePos.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "REMARK1", Trim$(txtREMARK1.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK2", Trim$(txtREMARK2.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK3", Trim$(txtREMARK3.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK4", Trim$(txtREMARK4.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK5", Trim$(txtREMARK5.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "RECEIVE_CASE1_NAME", Trim$(cboReceiveCase1Name.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECEIVE_CASE1_POS", Trim$(txtReceiveCase1Pos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECEIVE_CASE2_NAME", Trim$(cboReceiveCase2Name.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECEIVE_CASE2_POS", Trim$(txtReceiveCase2Pos.Text)) Then GoTo BEFORE_EXIT

   If proposeDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PROPOSE_DATE", DateDMY2YMD(proposeDate)) Then GoTo BEFORE_EXIT
   End If

   If controlBudgetDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONTROL_BUDGET_DATE", DateDMY2YMD(controlBudgetDate)) Then GoTo BEFORE_EXIT
   End If

   If auditDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "AUDIT_DATE", DateDMY2YMD(auditDate)) Then GoTo BEFORE_EXIT
   End If

   If approveDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", DateDMY2YMD(approveDate)) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "AUDIT_NAME", auditName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AUDIT_POS", auditPos) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "F101_NO", sF101_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_DATE", DateDMY2YMD(sF101_Date)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INFORM", sInform) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SUBJECT", sSubject) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REASON", sReason) Then GoTo BEFORE_EXIT
   
   If cboModule.listindex = 0 Then
      If Not SASDAddVar(gSASc, pSASD, "MODULE_PRICE", gModulePrice.PRICE) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "MODULE_PRICE", gModulePrice.PriceAndQuality) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "PROCURE_METHOD", strProcureMethod) Then GoTo BEFORE_EXIT
   
   If Trim$(txtProcureReason.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PROCURE_REASON", sProcure_reason) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "EXPECT_PRICE", sExpectprice) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EXPECT_DATE", sFinishdate) Then GoTo BEFORE_EXIT
   If cboDay.listindex = 0 Then
      If Not SASDAddVar(gSASc, pSASD, "EXPECT_DATE_TYPE", gExpectDate.Working) Then GoTo BEFORE_EXIT
   ElseIf cboDay.listindex = 1 Then
      If Not SASDAddVar(gSASc, pSASD, "EXPECT_DATE_TYPE", gExpectDate.NonWorking) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_NAME", sCommittee1_name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_POS", sCommittee1_pos) Then GoTo BEFORE_EXIT
   If Combo2(0).listindex = 0 Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_RES", gCommittee_res.Chairman) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_NAME", sCommittee2_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_POS", sCommittee2_pos) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_RES", gCommittee_res.Committee) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_NAME", sCommittee3_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_POS", sCommittee3_pos) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_RES", gCommittee_res.Committee) Then GoTo BEFORE_EXIT
   ElseIf Combo2(0).listindex = 1 Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_RES", gCommittee_res.Operate) Then GoTo BEFORE_EXIT
   End If

   If sCommittee4_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_G1_NAME", sCommittee4_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_G1_POS", sCommittee4_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee5_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_G1_NAME", sCommittee5_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_G1_POS", sCommittee5_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee6_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_G1_NAME", sCommittee6_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_G1_POS", sCommittee6_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee7_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_G2_NAME", sCommittee7_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_G2_POS", sCommittee7_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee8_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_G2_NAME", sCommittee8_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_G2_POS", sCommittee8_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee9_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_G2_NAME", sCommittee9_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_G2_POS", sCommittee9_pos) Then GoTo BEFORE_EXIT
   End If

   If cboProcureType.listindex = 0 Then
      If Option1(0).value = True And Option1(2).value = False Then
         If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.IntOrg) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Repair) Then GoTo BEFORE_EXIT
      ElseIf Option1(0).value = False And Option1(2).value = True Then
         If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.OverOrg) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Repair) Then GoTo BEFORE_EXIT
      End If
   ElseIf cboProcureType.listindex = 1 Or cboProcureType.listindex = 2 Then
      If Option1(0).value = True And Option1(2).value = False Then
         If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.IntOrg) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Stock) Then GoTo BEFORE_EXIT
      ElseIf Option1(0).value = False And Option1(2).value = True Then
         If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.OverOrg) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Stock) Then GoTo BEFORE_EXIT
      End If
   
      If cboProcureType.listindex = 1 Then
         If Not SASDAddVar(gSASc, pSASD, "STOCK_TYPE", "1") Then GoTo BEFORE_EXIT
      ElseIf cboProcureType.listindex = 2 Then
         If Not SASDAddVar(gSASc, pSASD, "STOCK_TYPE", "2") Then GoTo BEFORE_EXIT
      End If
   
   ElseIf cboProcureType.listindex = 3 Then
      If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.Private) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Private) Then GoTo BEFORE_EXIT
   End If
   mStack.Tot_price = ""
   mStack.Tot_lst = ""
   If Rowcount_INTORG <> 0 Then
   
      lngRowCount = 0
      For i = 1 To mcArrayF104_Right.ItemCount
         sPart_req_id = Trim$(mCArray3.data(i, CONST_EX1_F101_ID))
      
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_REQ_ID", sPart_req_id, lngRowCount) Then GoTo BEFORE_EXIT
         lngRowCount = lngRowCount + 1
      Next i
      If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_REQ_ID", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   
      lngRowCount = 0
      For i = 1 To mCArray.ItemCount
         sPART_ORDER = Trim$(mCArray.data(i, CONST_EX1_SEQ))
         sPART_ID = Trim$(mCArray.data(i, CONST_EX1_PART_ID))
         sUNIT_ID = Trim$(mCArray.data(i, CONST_EX1_UNIT_ID))
         sQUANTITY = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUANTITY)), 0, False)
         sQuantity_new = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUANTITY_NEW)), 0, False)
         sAvailable = Trim$(mCArray.data(i, CONST_EX1_AVAILABLE_STOCK))
      
         sLAST_PRICE_DATE = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_DATE))
         If cboVAT.listindex = 0 Then 'รวม vat และเป็น จัดซื้อ
            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE)) <> "" Then
               sLast_price = Format_Number(mLAST_PRICE(i), 2, False)
            Else
               sLast_price = mLAST_PRICE(i)
            End If
         Else
            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT)) <> "" Then
               sLast_price = Format_Number(mLAST_PRICE_NOVAT(i), 2, False)
            Else
               sLast_price = mLAST_PRICE_NOVAT(i)
            End If
         End If
         
         If Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE)) <> "" Then
            sQuotation_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE)), 2, False)
         Else
            sQuotation_price = Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE))
         End If
         If Not SASDAddVar_Array(gSASc, pSASD, "F101_ORDER_N", sPART_ORDER, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", sPART_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", sUNIT_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY_NEW", sQuantity_new, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "AVAILABLE_STOCK", sAvailable, lngRowCount) Then GoTo BEFORE_EXIT
         If sLAST_PRICE_DATE <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "LAST_PRICE_DATE", DateDMY2YMD(sLAST_PRICE_DATE), lngRowCount) Then GoTo BEFORE_EXIT
         End If
         If sLast_price <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "LAST_PRICE", sLast_price, lngRowCount) Then GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, pSASD, "QUOTATION_PRICE", sQuotation_price, lngRowCount) Then GoTo BEFORE_EXIT
         lngRowCount = lngRowCount + 1
         mStack.Tot_price = val(mStack.Tot_price) + (val(sQuotation_price) * val(sQUANTITY))

      Next
      If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_INTORG", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   End If
   If Rowcount_OVERORG <> 0 Then
      lngRowCount = 0
      For i = 1 To mcArrayF020_Right.ItemCount
         sF020_id = Trim$(mcArrayF020_Right.data(i, CONST_F020_RIGHT_ID))
         If Not SASDAddVar_Array(gSASc, pSASD, "F020_ID", sF020_id, lngRowCount) Then GoTo BEFORE_EXIT
         lngRowCount = lngRowCount + 1
      Next
      If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_REQ_ID", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   
      lngRowCount = 0
      For i = 1 To mCArray.ItemCount
         sPART_ORDER = Trim$(mCArray.data(i, CONST_EX1_SEQ))
         sPART_ID = Trim$(mCArray.data(i, CONST_EX1_PART_ID))
         sPart_code = Trim$(mCArray.data(i, CONST_EX1_PART_CODE))
         sQUANTITY = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUANTITY)), 0, False)
         sAvailable = Trim$(mCArray.data(i, CONST_EX1_AVAILABLE_STOCK))
         sUNIT_ID = Trim$(mCArray.data(i, CONST_EX1_UNIT_ID))
         sQuantity_new = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUANTITY_NEW)), 0, False)
         sLAST_PRICE_DATE = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_DATE))
         
         If cboVAT.listindex = 0 Then
            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE)) <> "" Then
               sLast_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE)), 2, False)
            Else
               sLast_price = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE))
            End If
         Else
            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT)) <> "" Then
               sLast_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT)), 2, False)
            Else
               sLast_price = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT))
            End If
         End If
      
         If Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE)) <> "" Then
            sQuotation_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE)), 2, False)
         Else
            sQuotation_price = Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE))
         End If
         If Not SASDAddVar_Array(gSASc, pSASD, "F101_ORDER_N", sPART_ORDER, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", sPART_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_CODE", sPart_code, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "AVAILABLE_STOCK", sAvailable, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", sUNIT_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY_NEW", sQuantity_new, lngRowCount) Then GoTo BEFORE_EXIT
         If sLAST_PRICE_DATE <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "LAST_PRICE_DATE", DateDMY2YMD(sLAST_PRICE_DATE), lngRowCount) Then GoTo BEFORE_EXIT
         End If
         If sLast_price <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "LAST_PRICE", sLast_price, lngRowCount) Then GoTo BEFORE_EXIT
         End If
         If sQuotation_price <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "QUOTATION_PRICE", sQuotation_price, lngRowCount) Then GoTo BEFORE_EXIT
         End If
         lngRowCount = lngRowCount + 1
         mStack.Tot_price = val(mStack.Tot_price) + (val(sQuotation_price) * val(sQUANTITY))
      Next
      If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_OVERORG", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   End If
   If Rowcount_PRIVATE <> 0 Then
      lngRowCount = 0
      For i = 1 To mCArray2.ItemCount
         sPART_ORDER = Trim$(mCArray2.data(i, CONST_EX2_SEQ))
         sDESCRIPTION = Trim$(mCArray2.data(i, CONST_EX2_DESPRIPTION))
         sUNIT = Trim$(mCArray2.data(i, CONST_EX2_UNIT))
         sQUANTITY = Format_Number(Trim$(mCArray2.data(i, CONST_EX2_QUANTITY)), 0, False)
         If Trim$(mCArray2.data(i, CONST_EX2_PRICE)) <> "" Then
            sPrice = Format_Number(Trim$(mCArray2.data(i, CONST_EX2_PRICE)), 2, False)
         Else
            sPrice = Trim$(mCArray2.data(i, CONST_EX2_PRICE))
         End If
         sDOH_ID = Trim$(mCArray2.data(i, CONST_EX2_DOH_ID))
         sSERVICE_PRIVATE_ID = Trim$(mCArray2.data(i, CONST_EX2_SERVICE_PRIVATE_ID))
         sSeqNo = Trim$(mCArray2.data(i, CONST_EX2_SEQ_NO))
         sDohNo = Trim$(Replace(mCArray2.data(i, CONST_EX2_DOH_NO), "-", ""))
         
         If Not SASDAddVar_Array(gSASc, pSASD, "F101_ORDER_N", sPART_ORDER, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESCRIPTION", sDESCRIPTION, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "UNIT", sUNIT, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", sPrice, lngRowCount) Then GoTo BEFORE_EXIT
         'If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", sDoh_id, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "S_SERVICE_PRIVATE_ID", sSERVICE_PRIVATE_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "SEQ_NO", sSeqNo, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO", sDohNo, lngRowCount) Then GoTo BEFORE_EXIT
         
         lngRowCount = lngRowCount + 1
         mStack.Tot_price = val(mStack.Tot_price) + (val(sPrice) * val(sQUANTITY))
         
         'Find Unique SERVICE_PRIVATE_ID + DOH_ID
         'ReDim Preserve arrPrivateServiceID(i - 1)
         'arrPrivateServiceID(i - 1) = sService_private_id
         If i = 1 Then
            ReDim Preserve arrPrivateService_ID(0)
            ReDim Preserve arrDOH_ID(0)
            arrPrivateService_ID(0) = sSERVICE_PRIVATE_ID
            arrDOH_ID(0) = sDOH_ID
         Else
         
            For j = 0 To UBound(arrPrivateService_ID)
               If arrPrivateService_ID(j) = sSERVICE_PRIVATE_ID Then
                  Exit For
               End If
               If j = UBound(arrPrivateService_ID) Then
                  ReDim Preserve arrPrivateService_ID(j + 1)
                  ReDim Preserve arrDOH_ID(j + 1)
                  arrPrivateService_ID(j + 1) = sSERVICE_PRIVATE_ID
                  arrDOH_ID(j + 1) = sDOH_ID
               End If
            Next j
         
         End If
         
      Next
      If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_PRIVATE", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
            
      For i = 0 To UBound(arrPrivateService_ID)
         If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_PRIVATE_ID", arrPrivateService_ID(i), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", arrDOH_ID(i), i) Then GoTo BEFORE_EXIT
      Next i
      If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_SERVICE_ID", CStr(UBound(arrPrivateService_ID) + 1)) Then GoTo BEFORE_EXIT
      
   End If
   mStack.Tot_lst = CStr(lngRowCount)

   If Not SASDAddVar(gSASc, pSASD, "TOT_LIST", mStack.Tot_lst) Then GoTo BEFORE_EXIT

   If m602_VAT_TYPE = "V" Then 'รวม VAT
      If cboProcureType.listindex = 3 Then 'เป็นจ้าง
         strNOVAT = Format_Number((CDbl_EX(Trim$(SmartTextBox6.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(SmartTextBox6.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strNOVAT, 2, False)) Then GoTo BEFORE_EXIT
      Else 'จัดซื้อ
         strNOVAT = Format_Number((CDbl_EX(Trim$(txtTotQuotationPrice.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(txtTotQuotationPrice.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strNOVAT, 2, False)) Then GoTo BEFORE_EXIT
      End If
   ElseIf m602_VAT_TYPE = "E" Then
      If cboProcureType.listindex = 3 Then 'เป็นจ้าง
         strNOVAT = Format_Number((CDbl_EX(Trim$(SmartTextBox6.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(SmartTextBox6.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strNOVAT, 2, False)) Then GoTo BEFORE_EXIT
      Else 'จัดซื้อ
         strNOVAT = Format_Number((CDbl_EX(Trim$(txtTotQuotationPrice.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(txtTotQuotationPrice.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strNOVAT, 2, False)) Then GoTo BEFORE_EXIT
      End If
   ElseIf m602_VAT_TYPE = "N" Then
      If cboProcureType.listindex = 3 Then 'เป็นจ้าง
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(txtTOT_AMOUNT_NOVAT2.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(txtTOT_AMOUNT_NOVAT2.Text, 2, False)) Then GoTo BEFORE_EXIT
      Else 'จัดซื้อ
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(txtTOT_AMOUNT_NOVAT.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(txtTOT_AMOUNT_NOVAT.Text, 2, False)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   
   If Not SASDAddVar(gSASc, pSASD, "REQ_BG_STEP", regBgStr) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E6_InsF101", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function LoadData(ByRef Errcode As Long, sCode As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount1 As Long
   Dim Rowcount2 As Long
   Dim Rowcount3 As Long
   Dim sData As String
   Dim pData() As String
   Dim pData2() As String
   Dim sMskDate As String
   Dim sUsrCreate As String, sUsrCreateDate As String
   Dim sUsrUpdate As String, sUsrUpdateDate As String
   Dim i As Long
   Dim sReqStatus As String
   Dim strTEMP As String
   Dim strLAST_PRICE As String
   Dim strLAST_PRICE_NOVAT As String

   LoadData = False
   mCArray.Clear
   mCGridEx.DataClear
   mCArray2.Clear
   mCGridEx2.DataClear
   mVAT_TYPE = ""

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_NO", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E6_GetF101", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      Errcode = ERR_CODE_NO_DATA
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   txtf101_no.Locked = False
   txtf101_no.Text = SASDGetValue(gSASc, rcode, "F101_NO")

   mCheckPro_Status = False
   mDOC_STATUS = SASDGetValue(gSASc, rcode, "DOC_STATUS")
   mReqBgStep = SASDGetValue(gSASc, rcode, "REQ_BG_STEP")
   chkRegBgStep.value = IIf(mReqBgStep = "Y", vbChecked, vbUnchecked)

   If mDOC_STATUS = gSTATUS_OK Then
      cboProcureMethod.Enabled = False
      mCheckPro_Status = True
   Else
      cboProcureMethod.Enabled = True
      mCheckPro_Status = False
      Frame6.Enabled = True
      Frame2.Enabled = True
   End If
   sMskDate = SASDGetValue(gSASc, rcode, "F101_DATE")
   If sMskDate <> gConstMskDate Then
      mskDate(0).Text = ThaiDate(sMskDate)
   End If
   txtSubject.Text = SASDGetValue(gSASc, rcode, "SUBJECT")
   txtInform.Text = SASDGetValue(gSASc, rcode, "INFORM")
   txtReason.Text = SASDGetValue(gSASc, rcode, "REASON")
   If SASDGetValue(gSASc, rcode, "REQ_TYPE") = gFlagForRepair.Repair Then
      cboProcureType.listindex = 0
   ElseIf SASDGetValue(gSASc, rcode, "REQ_TYPE") = gFlagForRepair.Stock Then
      If SASDGetValue(gSASc, rcode, "STOCK_TYPE") = "1" Then
         cboProcureType.listindex = 1
      ElseIf SASDGetValue(gSASc, rcode, "STOCK_TYPE") = "2" Then
         cboProcureType.listindex = 2
      End If
   ElseIf SASDGetValue(gSASc, rcode, "REQ_TYPE") = gFlagForRepair.Private Then
      cboProcureType.listindex = 3
   End If
   
   If SASDGetValue(gSASc, rcode, "MODULE_PRICE") = gModulePrice.PRICE Then
      cboModule.listindex = 0
   ElseIf SASDGetValue(gSASc, rcode, "MODULE_PRICE") = gModulePrice.PriceAndQuality Then
      cboModule.listindex = 1
   Else
      cboModule.listindex = -1
   End If
   
   If SASDGetValue(gSASc, rcode, "PROCURE_TYPE") = gProcureType.IntOrg Then
      Option1(0).value = True
      Option1(2).value = False
   ElseIf SASDGetValue(gSASc, rcode, "PROCURE_TYPE") = gProcureType.OverOrg Then
      Option1(0).value = False
      Option1(2).value = True
   Else
      Option1(0).value = False
      Option1(2).value = False
   End If
   If Option1(0).value = True Or Option1(2).value = True Then
      Frame2.Visible = False
      Frame6.Visible = True
      cmd1(0).Visible = False
   Else
      Frame2.Visible = True
      Frame6.Visible = False
      cmd1(1).Visible = False
   End If
   If cboProcureType.listindex <> 2 Then
      Option1(0).Visible = True
      Option1(2).Visible = True
   End If

   mF122FlagQualify = SASDGetValue(gSASc, rcode, "F122_FLAG_QUALIFY")
   mProcureMethod = SASDGetValue(gSASc, rcode, "PROCURE_METHOD")
   mProcureMethodDesc = SASDGetValue(gSASc, rcode, "PROCURE_METHOD_DESC")

   If mProcureMethod = gProcureMethod.Choose Then
      cboProcureMethod.Text = gProcureMethod.ChooseName
      mCurTab = 0
   ElseIf mProcureMethod = gProcureMethod.Specify Then
      cboProcureMethod.Text = gProcureMethod.SpecifyName
      mCurTab = 0
'   ElseIf mNewProcureMethod = "3" Then
'      cboProcureMethod.Text = gProcureMethod.PublishName1
'      mCurTab = 0
   ElseIf mProcureMethod = gProcureMethod.Ebidding Then
      cboProcureMethod.Text = gProcureMethod.EbiddingName
      mCurTab = 0
   ElseIf mProcureMethod = gProcureMethod.AnnQuotation Then
      cboProcureMethod.Text = gProcureMethod.AnnQuotationName
      mCurTab = 0
   ElseIf mProcureMethod = gProcureMethod.Deal Then
      cboProcureMethod.Text = gProcureMethod.DealName
      mCurTab = 0
   ElseIf mProcureMethod = gProcureMethod.Quotation Then
      cboProcureMethod.Text = gProcureMethod.QuotationName
      mCurTab = 0
   ElseIf mProcureMethod = gProcureMethod.Special Then
      cboProcureMethod.Text = gProcureMethod.SpecialName
      mCurTab = 0
   ElseIf mProcureMethod = gProcureMethod.Tender Then
      cboProcureMethod.Text = gProcureMethod.TenderName
      mCurTab = 1
   End If
   Call SetShowCurrentTab(mCurTab)

   SmartTextBox7.Text = SASDGetValue(gSASc, rcode, "DOC_NO")
   txtProcureReason.Text = SASDGetValue(gSASc, rcode, "PROCURE_REASON")
   txtFinishDate.Text = Trim$(SASDGetValue(gSASc, rcode, "EXPECT_DATE"))

   txtExpectPrice.Text = Format_Number(Trim$(SASDGetValue(gSASc, rcode, "EXPECT_PRICE")), 2, True)
   cboCommitName1.TextStamp SASDGetValue(gSASc, rcode, "COMMITTEE1_NAME")
   txtCommitPosition1.Text = SASDGetValue(gSASc, rcode, "COMMITTEE1_POS")
   If SASDGetValue(gSASc, rcode, "COMMITTEE1_RES") = gCommittee_res.Chairman Then
      Combo2(0).listindex = 0
      cboCommitName2.TextStamp SASDGetValue(gSASc, rcode, "COMMITTEE2_NAME")
      txtCommitPosition2.Text = SASDGetValue(gSASc, rcode, "COMMITTEE2_POS")
      If SASDGetValue(gSASc, rcode, "COMMITTEE2_RES") = gCommittee_res.Committee Then
         Combo2(1).listindex = 0
      End If
      cboCommitName3.TextStamp SASDGetValue(gSASc, rcode, "COMMITTEE3_NAME")
      txtCommitPosition3.Text = SASDGetValue(gSASc, rcode, "COMMITTEE3_POS")
      If SASDGetValue(gSASc, rcode, "COMMITTEE3_RES") = gCommittee_res.Committee Then
         Combo2(2).listindex = 0
      End If
      txtCommitPosition2.Locked = False
      txtCommitPosition3.Locked = False
      txtCommitPosition2.Enabled = True
      txtCommitPosition3.Enabled = True
      cboCommitName2.Enabled = True
      cboCommitName3.Enabled = True
   
   ElseIf SASDGetValue(gSASc, rcode, "COMMITTEE1_RES") = gCommittee_res.Operate Then
      Combo2(0).listindex = 1
      txtCommitPosition2.Locked = True
      txtCommitPosition3.Locked = True
      txtCommitPosition2.Enabled = False
      txtCommitPosition3.Enabled = False
      cboCommitName2.Enabled = False
      cboCommitName3.Enabled = False
   Else
      Call GetResMsg(0, GetMsg(Invalid_Data, vbNewLine & "ข้อมูล Committee ไม่ถูกต้อง"), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   cboCommitName4.TextStamp SASDGetValue(gSASc, rcode, "COMMITTEE1_G1_NAME")
   cboCommitName5.TextStamp SASDGetValue(gSASc, rcode, "COMMITTEE2_G1_NAME")
   cboCommitName6.TextStamp SASDGetValue(gSASc, rcode, "COMMITTEE3_G1_NAME")
   txtCommitPosition4.Text = SASDGetValue(gSASc, rcode, "COMMITTEE1_G1_POS")
   txtCommitPosition5.Text = SASDGetValue(gSASc, rcode, "COMMITTEE2_G1_POS")
   txtCommitPosition6.Text = SASDGetValue(gSASc, rcode, "COMMITTEE3_G1_POS")

   cboCommitName7.TextStamp SASDGetValue(gSASc, rcode, "COMMITTEE1_G2_NAME")
   cboCommitName8.TextStamp SASDGetValue(gSASc, rcode, "COMMITTEE2_G2_NAME")
   cboCommitName9.TextStamp SASDGetValue(gSASc, rcode, "COMMITTEE3_G2_NAME")
   txtCommitPosition7.Text = SASDGetValue(gSASc, rcode, "COMMITTEE1_G2_POS")
   txtCommitPosition8.Text = SASDGetValue(gSASc, rcode, "COMMITTEE2_G2_POS")
   txtCommitPosition9.Text = SASDGetValue(gSASc, rcode, "COMMITTEE3_G2_POS")

   If SASDGetValue(gSASc, rcode, "EXPECT_DATE_TYPE") = gExpectDate.Working Then
      cboDay.Text = gExpectDate.WorkingName
   ElseIf SASDGetValue(gSASc, rcode, "EXPECT_DATE_TYPE") = gExpectDate.NonWorking Then
      cboDay.Text = gExpectDate.NonWorkingName
   End If

   sUsrCreate = SASDGetValue(gSASc, rcode, "CREATE_USER")
   sUsrCreateDate = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
   sUsrUpdate = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   sUsrUpdateDate = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")
   txtUserCreate.Text = sUsrCreate
   txtDateCreate.Text = ThaiDate(sUsrCreateDate)
   txtUserModify.Text = sUsrUpdate
   txtDateModify.Text = ThaiDate(sUsrUpdateDate)
   mStack.F101_ID = SASDGetValue(gSASc, rcode, "F101_ID")
   mStack.Tot_lst = SASDGetValue(gSASc, rcode, "TOT_LIST")
   mStack.Tot_price = SASDGetValue(gSASc, rcode, "TOT_AMOUNT")

   mVAT_TYPE = SASDGetValue(gSASc, rcode, "VAT_TYPE")
   If mVAT_TYPE = "N" Then
      cboVAT.listindex = 2
   ElseIf mVAT_TYPE = "E" Then
      cboVAT.listindex = 1
   Else
      cboVAT.listindex = 0
   End If

   txtVAT.Text = SASDGetValue(gSASc, rcode, "VAT_RATE")
   txtVAT.Enabled = False

   cboProposeName.TextStamp SASDGetValue(gSASc, rcode, "PROPOSE_NAME")
   txtProposePos.Text = SASDGetValue(gSASc, rcode, "PROPOSE_POS")
   cboControlBudgetName.TextStamp SASDGetValue(gSASc, rcode, "CONTROL_BUDGET_NAME")
   txtControlBudgetPos.Text = SASDGetValue(gSASc, rcode, "CONTROL_BUDGET_POS")
   cboApproveName.TextStamp SASDGetValue(gSASc, rcode, "APPROVE_NAME")
   txtApprovePos.Text = SASDGetValue(gSASc, rcode, "APPROVE_POS")

   cboReceiveCase1Name.Text = SASDGetValue(gSASc, rcode, "RECEIVE_CASE1_NAME")
   txtReceiveCase1Pos.Text = SASDGetValue(gSASc, rcode, "RECEIVE_CASE1_POS")
   cboReceiveCase2Name.Text = SASDGetValue(gSASc, rcode, "RECEIVE_CASE2_NAME")
   txtReceiveCase2Pos.Text = SASDGetValue(gSASc, rcode, "RECEIVE_CASE2_POS")

   mAccImplementFlag = SmartIIf(SASDGetValue(gSASc, rcode, "ACC_IMPLEMENT_FLAG") = "Y", True, False)

   txtREMARK1.Text = SASDGetValue(gSASc, rcode, "REMARK1")
   txtREMARK2.Text = SASDGetValue(gSASc, rcode, "REMARK2")
   txtREMARK3.Text = SASDGetValue(gSASc, rcode, "REMARK3")
   txtREMARK4.Text = SASDGetValue(gSASc, rcode, "REMARK4")
   txtREMARK5.Text = SASDGetValue(gSASc, rcode, "REMARK5")

   cboAuditName.TextStamp (SASDGetValue(gSASc, rcode, "AUDIT_NAME"))
   txtAuditPos.Text = (SASDGetValue(gSASc, rcode, "AUDIT_POS"))

   mskDate(1).Text = GetDate(ThaiDate(SASDGetValue(gSASc, rcode, "PROPOSE_DATE")))
   mskDate(2).Text = GetDate(ThaiDate(SASDGetValue(gSASc, rcode, "CONTROL_BUDGET_DATE")))
   mskDate(3).Text = GetDate(ThaiDate(SASDGetValue(gSASc, rcode, "APPROVE_DATE")))
   mskDate(4).Text = GetDate(ThaiDate(SASDGetValue(gSASc, rcode, "AUDIT_DATE")))

   mReqStatus = SASDGetValue(gSASc, rcode, "REQ_STATUS")
   sReqStatus = Trim$(SASDGetValue(gSASc, rcode, "REQ_STATUS_DESC"))

   If sReqStatus <> "" Then
      lblReqStatus.Caption = "สถานะ - " & sReqStatus
   Else
      lblReqStatus.Caption = ""
   End If

   If ((SASDGetValue(gSASc, rcode, "REQ_TYPE") = gFlagForRepair.Repair) Or (SASDGetValue(gSASc, rcode, "REQ_TYPE") = gFlagForRepair.Stock)) Then
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_1")
      Rowcount1 = val(sData)
      ReDim pData(CONST_EX1_COL_COUNT - 1) As String
      mTot_quotation_price = ""
   
      ReDim mLAST_PRICE(Rowcount1) As String
      ReDim mLAST_PRICE_NOVAT(Rowcount1) As String
      mLAST_PRICE_ROW_COUNT = Rowcount1
   
      For i = 0 To Rowcount1 - 1
         pData(CONST_EX1_SEQ) = i + 1
         pData(CONST_EX1_NO) = SASDGetValue_Array(gSASc, rcode, "F101_ORDER_N", i)
         pData(CONST_EX1_F101_ID) = SASDGetValue_Array(gSASc, rcode, "F101_ID", i)
         pData(CONST_EX1_PART_ID) = SASDGetValue_Array(gSASc, rcode, "PART_ID", i)
         pData(CONST_EX1_PART_CODE) = SASDGetValue_Array(gSASc, rcode, "PART_CODE", i)
         pData(CONST_EX1_PART_NAME) = SASDGetValue_Array(gSASc, rcode, "PART_NAME", i)
         pData(CONST_EX1_MAKE_ID) = SASDGetValue_Array(gSASc, rcode, "MAKE_ID", i)
         pData(CONST_EX1_MAKE_CODE) = SASDGetValue_Array(gSASc, rcode, "MAKE_CODE", i)
         pData(CONST_EX1_MAKE_NAME) = SASDGetValue_Array(gSASc, rcode, "MAKE_NAME", i)
         pData(CONST_EX1_UNIT_ID) = val(SASDGetValue_Array(gSASc, rcode, "UNIT_ID", i))
         pData(CONST_EX1_UNIT_CODE) = val(SASDGetValue_Array(gSASc, rcode, "UNIT_CODE", i))
         pData(CONST_EX1_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, rcode, "UNIT_SHORT_NAME", i)
  
         pData(CONST_EX1_QUANTITY_NEW) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i), 0, True)
         pData(CONST_EX1_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i), 0, True)
         pData(CONST_EX1_LAST_PRICE_DATE) = ThaiDate(SASDGetValue_Array(gSASc, rcode, "LAST_PRICE_DATE", i))
      
         If cboVAT.listindex = 0 Then 'VAT
            strLAST_PRICE = Format(SASDGetValue_Array(gSASc, rcode, "LAST_PRICE", i), "#,##0.00")
            mLAST_PRICE(i + 1) = strLAST_PRICE
            strLAST_PRICE_NOVAT = Format_Number((CDbl_EX(Trim$(strLAST_PRICE)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
            mLAST_PRICE_NOVAT(i + 1) = strLAST_PRICE_NOVAT
         ElseIf cboVAT.listindex = 1 Then 'EX VAT
            strLAST_PRICE_NOVAT = Format(SASDGetValue_Array(gSASc, rcode, "LAST_PRICE", i), "#,##0.00")
            mLAST_PRICE_NOVAT(i + 1) = strLAST_PRICE_NOVAT
            strLAST_PRICE = Format_Number((CDbl_EX(strLAST_PRICE_NOVAT) + ((CDbl_EX(strLAST_PRICE_NOVAT) * CDbl_EX(txtVAT.Text)) / 100)), 2, True)
            mLAST_PRICE(i + 1) = strLAST_PRICE
         ElseIf cboVAT.listindex = 2 Then 'NO VAT
            strLAST_PRICE_NOVAT = Format(SASDGetValue_Array(gSASc, rcode, "LAST_PRICE", i), "#,##0.00")
            mLAST_PRICE_NOVAT(i + 1) = strLAST_PRICE_NOVAT
            strLAST_PRICE = Format_Number((CDbl_EX(strLAST_PRICE_NOVAT) + ((CDbl_EX(strLAST_PRICE_NOVAT) * CDbl_EX(txtVAT.Text)) / 100)), 2, True)
            mLAST_PRICE(i + 1) = strLAST_PRICE
         End If
      
         If cboVAT.listindex = 2 Or cboVAT.listindex = 1 Then
            pData(CONST_EX1_LAST_PRICE) = strLAST_PRICE_NOVAT
            pData(CONST_EX1_LAST_PRICE_NOVAT) = strLAST_PRICE_NOVAT
         Else
            pData(CONST_EX1_LAST_PRICE) = strLAST_PRICE
            pData(CONST_EX1_LAST_PRICE_NOVAT) = strLAST_PRICE_NOVAT
         End If
      
         pData(CONST_EX1_QUOTATION_PRICE) = Trim$(SASDGetValue_Array(gSASc, rcode, "QUOTATION_PRICE", i))
         If pData(CONST_EX1_QUOTATION_PRICE) <> "" Then
            pData(CONST_EX1_QUOTATION_PRICE) = Format_Number(pData(CONST_EX1_QUOTATION_PRICE), 2, True)
            pData(CONST_EX1_TOT_QUOTATION_PRICE) = Format_Number(val(Trim$(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i))) * val(Format_Number(Trim$(SASDGetValue_Array(gSASc, rcode, "QUOTATION_PRICE", i)), 2, False)), 2, True)
            mTot_quotation_price = Format_Number(val(Format_Number(Trim$(mTot_quotation_price), 2, False)) + val(Format_Number(Trim$(pData(CONST_EX1_TOT_QUOTATION_PRICE)), 2, False)), 2, True)
         Else
            pData(CONST_EX1_TOT_QUOTATION_PRICE) = ""
            mTot_quotation_price = ""
         End If
         If pData(CONST_EX1_LAST_PRICE_DATE) = CONST_INITIAL_DATE And val(pData(CONST_EX1_LAST_PRICE)) = 0 Then
            pData(CONST_EX1_LAST_PRICE_DATE) = ""
            pData(CONST_EX1_LAST_PRICE) = ""
            pData(CONST_EX1_LAST_PRICE_NOVAT) = ""
         End If
         mCArray.Add pData
      Next
      mCGridEx.Rebind
   ElseIf (SASDGetValue(gSASc, rcode, "REQ_TYPE") = gFlagForRepair.Private) Then
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_2")
      Rowcount2 = val(sData)
      ReDim pData2(CONST_EX2_COL_COUNT - 1) As String
      mTot_quotation_price_ex2 = ""
      For i = 0 To Rowcount2 - 1
         pData2(CONST_EX2_SEQ) = i + 1
         pData2(CONST_EX2_NO) = SASDGetValue_Array(gSASc, rcode, "F101_ORDER_N", i)
         pData2(CONST_EX2_F101_ID) = SASDGetValue_Array(gSASc, rcode, "F101_ID", i)
         pData2(CONST_EX2_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i), 0, True)
         pData2(CONST_EX2_UNIT) = SASDGetValue_Array(gSASc, rcode, "UNIT", i)
         pData2(CONST_EX2_DESPRIPTION) = SASDGetValue_Array(gSASc, rcode, "DESCRIPTION", i)
         pData2(CONST_EX2_PRICE) = Trim$(SASDGetValue_Array(gSASc, rcode, "PRICE", i))
         pData2(CONST_EX2_SERVICE_PRIVATE_ID) = Trim$(SASDGetValue_Array(gSASc, rcode, "S_SERVICE_PRIVATE_ID", i))
         pData2(CONST_EX2_DOH_NO) = Format_MachineEx(Trim$(SASDGetValue_Array(gSASc, rcode, "S_DOH_NO", i)))
         pData2(CONST_EX2_SEQ_NO) = Trim$(SASDGetValue_Array(gSASc, rcode, "SEQ_NO", i))
         
         If pData2(CONST_EX2_PRICE) <> "" Then
            pData2(CONST_EX2_PRICE) = Format_Number(pData2(CONST_EX2_PRICE), 2, True)
            pData2(CONST_EX2_TOT_PRICE) = Format_Number(val(Trim$(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i))) * val(Format_Number(Trim$(SASDGetValue_Array(gSASc, rcode, "PRICE", i)), 2, False)), 2, True)
            mTot_quotation_price_ex2 = Format_Number(val(Format_Number(Trim$(mTot_quotation_price_ex2), 2, False)) + val(Format_Number(Trim$(pData2(CONST_EX2_TOT_PRICE)), 2, False)), 2, True)
         Else
            pData2(CONST_EX2_TOT_PRICE) = ""
            mTot_quotation_price_ex2 = ""
         End If
         mCArray2.Add pData2
      Next
      mCGridEx2.Rebind
   End If

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function Load_F020_Master(ByRef Errcode As Long, ByRef mcArrayF020_Left As CgrdArray, ByRef mcArrayF020_Right As CgrdArray) As Boolean
   On Error GoTo ErrHandle
   Dim rcode As Long
   Dim pSASD As Long
   Dim sHaveLike As String
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim result As String
   Dim pData() As String
   Dim sData As String
   Dim i As Long

   mcArrayF020_Left.Clear
   If Not mF020_CHOOSE Then
      mcArrayF020_Right.Clear
   End If
   
   pSASD = gSASc.SASDAlloc
   sHaveLike = "N"
   If Not SASDAddVar(gSASc, pSASD, "F020_NO_LIKE", sHaveLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If cboProcureType.listindex = 0 Then
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Repair) Then GoTo BEFORE_EXIT
   ElseIf cboProcureType.listindex = 1 Then
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Stock) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STOCK_TYPE", "1") Then GoTo BEFORE_EXIT
   ElseIf cboProcureType.listindex = 2 Then
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Stock) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STOCK_TYPE", "2") Then GoTo BEFORE_EXIT
   ElseIf cboProcureType.listindex = 3 Then
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Private) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "T") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F020_STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_FOR_F101", "Y") Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_LstF020", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      Errcode = ERR_CODE_NO_DATA
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Add_Data_Fail, "เอกสารพ.20 ได้ถูกเลือกไปหมดแล้ว"), sData, vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_F020_LEFT_COL_COUNT - 1) As String
   
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pData(CONST_F020_LEFT_ID) = pDataReturn(0)
      pData(CONST_F020_LEFT_NO) = pDataReturn(1)
      pData(CONST_F020_LEFT_DATE) = UserDateToThai(pDataReturn(2))
      Select Case pDataReturn(9)
         Case gReqStatus.Approve: pData(CONST_F020_LEFT_DOC_STATUS) = "อนุมัติ"
         Case gReqStatus.Open: pData(CONST_F020_LEFT_DOC_STATUS) = "รอดำเนินการจัดซื้อ"
         Case gReqStatus.Close: pData(CONST_F020_LEFT_DOC_STATUS) = "ปิด"
         Case gReqStatus.Procument: pData(CONST_F020_LEFT_DOC_STATUS) = "อยู่ระหว่างการจัดซื้อ"
         Case gReqStatus.CANCEL: pData(CONST_F020_LEFT_DOC_STATUS) = "ยกเลิก"
         Case gReqStatus.OverOrg: pData(CONST_F020_LEFT_DOC_STATUS) = "ขอเบิกข้ามศูนย์เครื่องจักรกล"
         Case gReqStatus.Quotation: pData(CONST_F020_LEFT_DOC_STATUS) = "เปรียบเทียบราคา"
         Case gReqStatus.Request: pData(CONST_F020_LEFT_DOC_STATUS) = "ขออนุมัติวงเงิน"
      End Select
      
      If mcArrayF020_Right.ItemCount > 0 Then
         result = mcArrayF020_Right.FindItem(0, pData(CONST_F020_LEFT_ID))
         If result = 0 Then
            mcArrayF020_Left.Add pData
         End If
      Else
         mcArrayF020_Left.Add pData
      End If

   Next

   Load_F020_Master = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Load_F020_Master")
   Err.Raise gErrhandler.LastErrNo, "Load_F020_Master", gErrhandler.LastErrMsg
End Function

Private Function Load_F104_Master(ByRef Errcode As Long, ByRef mcArrayF104_Left As CgrdArray, ByRef mcArrayF104_Right As CgrdArray) As Boolean
   On Error GoTo ErrHandle
   Dim rcode As Long
   Dim pSASD As Long
   Dim lngOutCode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sHaveLike As String
   Dim pData() As String
   Dim i As Long
   Dim result As String
   Dim blnCondition As Boolean
   Dim pDataReturn() As String
   Dim lngRowCount As Long, lngColCount As Long

   Load_F104_Master = False
   mcArrayF104_Left.Clear
   If Not mF104_CHOOSE Then
      mcArrayF104_Right.Clear
   End If

   blnCondition = False
   pSASD = gSASc.SASDAlloc
   sHaveLike = "N"
   If Not SASDAddVar(gSASc, pSASD, "F104_NO_LIKE", sHaveLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.IntOrg) Then GoTo BEFORE_EXIT
   If cboProcureType.listindex = 0 Then
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Repair) Then GoTo BEFORE_EXIT
   ElseIf cboProcureType.listindex = 1 Then
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Stock) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STOCK_TYPE", "1") Then GoTo BEFORE_EXIT
   ElseIf cboProcureType.listindex = 2 Then
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Stock) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "STOCK_TYPE", "2") Then GoTo BEFORE_EXIT
   ElseIf cboProcureType.listindex = 3 Then
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Private) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_LstF104", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      Errcode = ERR_CODE_NO_DATA
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Add_Data_Fail, "เอกสารพ.1-04 ได้ถูกเลือกไปหมดแล้ว"), sData, vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_F104_LEFT_COL_COUNT - 1) As String

   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pData(CONST_F104_LEFT_ID) = pDataReturn(0)
      pData(CONST_F104_LEFT_NO) = pDataReturn(1)
      pData(CONST_F104_LEFT_DATE) = UserDateToThai(pDataReturn(2))
      If pDataReturn(7) = gReqStatus.Approve Then
         pData(CONST_F104_LEFT_D0C_STATUS) = "อนุมัติ"
      ElseIf pDataReturn(7) = gReqStatus.Open Then
         pData(CONST_F104_LEFT_D0C_STATUS) = "เปิด"
      ElseIf pDataReturn(7) = gReqStatus.Close Then
         pData(CONST_F104_LEFT_D0C_STATUS) = "ปิด"
      ElseIf pDataReturn(7) = gReqStatus.Procument Then
         pData(CONST_F104_LEFT_D0C_STATUS) = "จัดซื้อ"
      ElseIf pDataReturn(7) = gReqStatus.CANCEL Then
         pData(CONST_F104_LEFT_D0C_STATUS) = "ยกเลิก"
      ElseIf pDataReturn(7) = gReqStatus.OverOrg Then
         pData(CONST_F104_LEFT_D0C_STATUS) = "ขอเบิกข้ามศูนย์เครื่องจักรกล"
      ElseIf pDataReturn(7) = gReqStatus.Quotation Then
         pData(CONST_F104_LEFT_D0C_STATUS) = "เปรียบเทียบราคา"
      ElseIf pDataReturn(7) = gReqStatus.Request Then
         pData(CONST_F104_LEFT_D0C_STATUS) = "ขออนุมัติวงเงิน"
      End If
      
      If mcArrayF104_Right.ItemCount > 0 Then
         result = mcArrayF104_Right.FindItem(0, pData(CONST_F104_LEFT_ID))
         If result = 0 Then
            mcArrayF104_Left.Add pData
         End If
      Else
         mcArrayF104_Left.Add pData
      End If
      
   Next i
   
   Load_F104_Master = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Load_F104_Master")
   Err.Raise gErrhandler.LastErrNo, "Load_F104_Master", gErrhandler.LastErrMsg
End Function

'Private Function Load_LstEa2_D(ByRef Errcode As Long, sCode As String) As Boolean
'   On Error GoTo ErrHandle
'   Dim pSASD As Long
'   Dim rcode As Long
'   Dim sData As String
'   Dim sDOH_NO As String
'   Dim pData() As String
'   Dim i As Long
'   Load_LstEa2_D = False
'   mCArray.Clear
'   mCArray2.Clear
'   mCGridEx.DataClear
'   mCGridEx2.DataClear
'
'   pSASD = gSASc.SASDAlloc
'   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "SERVICE_PRIVATE_ID", sCode) Then GoTo BEFORE_EXIT
'
'   If Not CallService(gSASc, "E6_LstEa2_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'
'   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'   If val(sData) = RET_DATA_NOT_FOUND Then
'      mCGridEx.Rebind
'      Load_LstEa2_D = True
'      Errcode = ERR_CODE_NO_DATA
'      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
'      GoTo BEFORE_EXIT
'   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
'
'   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
'   Rowcount_INTORG = 0
'   Rowcount_OVERORG = 0
'   Rowcount_PRIVATE = val(sData)
'   ReDim pData(CONST_EX2_COL_COUNT - 1) As String
'   mTot_quotation_price_ex2 = ""
'   For i = 0 To Rowcount_PRIVATE - 1
'      pData(CONST_EX2_SEQ) = i + 1
'      pData(CONST_EX2_NO) = SASDGetValue_Array(gSASc, rcode, "F101_ORDER_N", i)
'      pData(CONST_EX2_SERVICE_PRIVATE_ID) = SASDGetValue_Array(gSASc, rcode, "SERVICE_PRIVATE_ID", i)
'      pData(CONST_EX2_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_ID", i)
'      pData(CONST_EX2_DESPRIPTION) = Format_Machine(SASDGetValue_Array(gSASc, rcode, "DOH_NO", i), True) & " " & _
'         SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i) & " " & _
'         SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_NAME", i) & " " & _
'         SASDGetValue_Array(gSASc, rcode, "REPAIR_DESC", i)
'      pData(CONST_EX2_DOH_ID) = SASDGetValue_Array(gSASc, rcode, "DOH_ID", i)
'      pData(CONST_EX2_FLAG_FOR_DEL) = gFlagForDelete.Undelete
'      mCArray2.Add pData
'   Next
'   mCGridEx2.Rebind
'   Load_LstEa2_D = True
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "Load_LstEa2_D")
'   Err.Raise gErrhandler.LastErrNo, "Load_LstEa2_D", gErrhandler.LastErrMsg
'End Function

Private Function Load_LstEa2_D(ByRef Errcode As Long, sCode() As String, RowCount As Integer) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sDOH_NO As String
   Dim pData() As String
   Dim i As Long
   
   Load_LstEa2_D = False
   mCArray.Clear
   mCArray2.Clear
   mCGridEx.DataClear
   mCGridEx2.DataClear

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "SERVICE_PRIVATE_ID", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", RowCount) Then GoTo BEFORE_EXIT
   For i = 0 To RowCount - 1
      If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_PRIVATE_ID", sCode(i), i) Then GoTo BEFORE_EXIT
   Next
   
   If Not CallService(gSASc, "E6_LstEa2_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      Load_LstEa2_D = True
      Errcode = ERR_CODE_NO_DATA
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   Rowcount_INTORG = 0
   Rowcount_OVERORG = 0
   
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount_PRIVATE = val(sData)
   
   ReDim pData(CONST_EX2_COL_COUNT - 1) As String
   mTot_quotation_price_ex2 = ""
   For i = 0 To Rowcount_PRIVATE - 1
      pData(CONST_EX2_SEQ) = i + 1
      pData(CONST_EX2_NO) = SASDGetValue_Array(gSASc, rcode, "F101_ORDER_N", i)
      pData(CONST_EX2_SERVICE_PRIVATE_ID) = SASDGetValue_Array(gSASc, rcode, "SERVICE_PRIVATE_ID", i)
      pData(CONST_EX2_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_ID", i)
      pData(CONST_EX2_DOH_NO) = Format_Machine(SASDGetValue_Array(gSASc, rcode, "DOH_NO", i), True)
      pData(CONST_EX2_DESPRIPTION) = Format_Machine(SASDGetValue_Array(gSASc, rcode, "DOH_NO", i), True) & " " & _
         SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i) & " " & _
         SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_NAME", i) & " " & _
         SASDGetValue_Array(gSASc, rcode, "REPAIR_DESC", i)
      pData(CONST_EX2_DOH_ID) = SASDGetValue_Array(gSASc, rcode, "DOH_ID", i)
      pData(CONST_EX2_FLAG_FOR_DEL) = gFlagForDelete.Undelete
      pData(CONST_EX2_SEQ_NO) = SASDGetValue_Array(gSASc, rcode, "SEQ_NO", i)
      mCArray2.Add pData
   
   Next
   mCGridEx2.Rebind
   Load_LstEa2_D = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Load_LstEa2_D")
   Err.Raise gErrhandler.LastErrNo, "Load_LstEa2_D", gErrhandler.LastErrMsg
End Function
Private Function Load_LstF020_D(ByRef Errcode As Long, sCode As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData() As String
   Dim strTEMP As String
   Dim i As Long
   Dim strLATEST_LOWER As String
   Dim strLATEST_LOWER_NOVAT As String

   Load_LstF020_D = False
   mCArray.Clear
   mCArray2.Clear
   mCGridEx.DataClear
   mCGridEx2.DataClear

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F020_ID", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_LstF020_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount_INTORG = 0
   Rowcount_PRIVATE = 0
   Rowcount_OVERORG = val(sData)
   ReDim pData(CONST_EX1_COL_COUNT - 1) As String
   mTot_quotation_price = ""

   For i = 0 To Rowcount_OVERORG - 1
      pData(CONST_EX1_SEQ) = i + 1
      pData(CONST_EX1_NO) = SASDGetValue_Array(gSASc, rcode, "F020_ORDER_N", i)
      pData(CONST_EX1_F020_ID) = SASDGetValue_Array(gSASc, rcode, "F020_ID", i)
      pData(CONST_EX1_PART_ID) = SASDGetValue_Array(gSASc, rcode, "PART_ID", i)
      pData(CONST_EX1_PART_CODE) = SASDGetValue_Array(gSASc, rcode, "PART_CODE", i)
      pData(CONST_EX1_PART_NAME) = SASDGetValue_Array(gSASc, rcode, "PART_NAME", i)
      pData(CONST_EX1_MAKE_ID) = SASDGetValue_Array(gSASc, rcode, "MAKE_ID", i)
      pData(CONST_EX1_MAKE_CODE) = SASDGetValue_Array(gSASc, rcode, "MAKE_CODE", i)
      pData(CONST_EX1_MAKE_NAME) = SASDGetValue_Array(gSASc, rcode, "MAKE_NAME", i)
      pData(CONST_EX1_UNIT_ID) = val(SASDGetValue_Array(gSASc, rcode, "UNIT_ID", i))
      pData(CONST_EX1_UNIT_CODE) = val(SASDGetValue_Array(gSASc, rcode, "UNIT_CODE", i))
      pData(CONST_EX1_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, rcode, "UNIT_SHORT_NAME", i)
      pData(CONST_EX1_QUANTITY_NEW) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY_NEW", i), 0, True)
      pData(CONST_EX1_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i), 0, True)
      pData(CONST_EX1_AVAILABLE_STOCK) = SASDGetValue_Array(gSASc, rcode, "AVAILABLE_STOCK", i)
      pData(CONST_EX1_LAST_PRICE_DATE) = ThaiDate(SASDGetValue_Array(gSASc, rcode, "F128_DATE", i))
      
      strLATEST_LOWER = SASDGetValue_Array(gSASc, rcode, "LATEST_LOWER", i)
      strLATEST_LOWER_NOVAT = SASDGetValue_Array(gSASc, rcode, "LATEST_LOWER_NOVAT", i)
      
      If Trim$(strLATEST_LOWER) <> "" Then
         pData(CONST_EX1_LAST_PRICE) = Format_Number(SASDGetValue_Array(gSASc, rcode, "LATEST_LOWER", i), 2, True)
      Else
         pData(CONST_EX1_LAST_PRICE) = ""
      End If
      If Trim$(strLATEST_LOWER_NOVAT) <> "" Then
         pData(CONST_EX1_LAST_PRICE_NOVAT) = Format_Number(SASDGetValue_Array(gSASc, rcode, "LATEST_LOWER_NOVAT", i), 2, True)
      Else
         pData(CONST_EX1_LAST_PRICE_NOVAT) = ""
      End If
      
      If pData(CONST_EX1_LAST_PRICE_DATE) = CONST_INITIAL_DATE And val(pData(CONST_EX1_LAST_PRICE)) = 0 Then
         pData(CONST_EX1_LAST_PRICE_DATE) = ""
         pData(CONST_EX1_LAST_PRICE) = ""
      End If
      
      mCArray.Add pData
   Next
   mCGridEx.Rebind

   Load_LstF020_D = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Load_LstF020_D")
   Err.Raise gErrhandler.LastErrNo, "Load_LstF020_D", gErrhandler.LastErrMsg
End Function

Private Function Load_LstMultiF020_D() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pData() As String
   Dim sData As String
   Dim pMsg As String
   Dim pMsgDetail As String

   Dim sF020_id As String
   Dim sF020_no As String
   Dim sLast_price As String
   Dim sLast_price_novat As String
   Dim sF101_Date As String
   
   Dim i As Long
   Dim lngRowCount As Long

   Call ClearField(3)
   SmartTextBox7.Text = ""
   mCArray3.Clear
   mCArray.Clear
   mCGridEx.DataClear
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   lngRowCount = 0
   
   SmartTextBox7.Text = ""
   For i = 1 To mcArrayF020_Right.ItemCount
      
      If i <> 1 Then sF020_no = sF020_no & " , "
      
      sF020_no = sF020_no & Trim$(mcArrayF020_Right.data(i, CONST_F020_RIGHT_NO))
      
      sF020_id = Trim$(mcArrayF020_Right.data(i, CONST_F020_RIGHT_ID))
      If Not SASDAddVar_Array(gSASc, pSASD, "F020_ID", CStr(sF020_id), lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   Next
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INITIAL_DATE", DateDMY2YMD(CONST_INITIAL_DATE)) Then GoTo BEFORE_EXIT
   If mskDate(0).Text = gConstMskDate Then
      sF101_Date = DateDMY2YMD(Left$(GetServerUserDate(), 10))
   Else
      sF101_Date = DateDMY2YMD(mskDate(0).Text)
   End If
   If Not SASDAddVar(gSASc, pSASD, "F101_DATE", sF101_Date) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_LstMultiF020_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If val(sData) = RET_DATA_NOT_FOUND Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(No_Data_Found), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      gDetail = pMsg
      Call GetResMsg(0, GetMsg(Load_Data_Fail, pMsgDetail), pMsg, vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_DUPLICATE_DATA Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & "เลขที่"), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount_OVERORG = val(sData)
   Rowcount_PRIVATE = 0
   Rowcount_INTORG = 0

   ReDim pData(CONST_EX1_COL_COUNT - 1) As String
   For i = 0 To mcArrayF020_Right.ItemCount - 1
      pData(CONST_EX1_F020_ID) = SASDGetValue_Array(gSASc, rcode, "PART_REQ_ID", i)
      mCArray3.Add pData
   Next

   ReDim pData(CONST_EX1_COL_COUNT - 1) As String
   mTot_quotation_price = ""
   
   ReDim mLAST_PRICE(Rowcount_OVERORG) As String
   ReDim mLAST_PRICE_NOVAT(Rowcount_OVERORG) As String
   mLAST_PRICE_ROW_COUNT = Rowcount_OVERORG

   For i = 0 To Rowcount_OVERORG - 1
      pData(CONST_EX1_SEQ) = i + 1
      pData(CONST_EX1_NO) = SASDGetValue_Array(gSASc, rcode, "PART_ORDER", i)
      pData(CONST_EX1_F020_ID) = sF020_id
      pData(CONST_EX1_PART_ID) = SASDGetValue_Array(gSASc, rcode, "PART_ID", i)
      pData(CONST_EX1_PART_CODE) = SASDGetValue_Array(gSASc, rcode, "PART_CODE", i)
      pData(CONST_EX1_PART_NAME) = SASDGetValue_Array(gSASc, rcode, "PART_NAME", i)
      pData(CONST_EX1_MAKE_ID) = SASDGetValue_Array(gSASc, rcode, "MAKE_ID", i)
      pData(CONST_EX1_MAKE_CODE) = SASDGetValue_Array(gSASc, rcode, "MAKE_CODE", i)
      pData(CONST_EX1_MAKE_NAME) = SASDGetValue_Array(gSASc, rcode, "MAKE_NAME", i)
      pData(CONST_EX1_UNIT_ID) = val(SASDGetValue_Array(gSASc, rcode, "UNIT_ID", i))
      pData(CONST_EX1_UNIT_CODE) = val(SASDGetValue_Array(gSASc, rcode, "UNIT_CODE", i))
      pData(CONST_EX1_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, rcode, "UNIT_SHORT_NAME", i)
      pData(CONST_EX1_QUANTITY_NEW) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY_NEW", i), 0, True)
      pData(CONST_EX1_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i), 0, True)
      pData(CONST_EX1_AVAILABLE_STOCK) = SASDGetValue_Array(gSASc, rcode, "AVAILABLE_STOCK", i)
      pData(CONST_EX1_LAST_PRICE_DATE) = ThaiDate(SASDGetValue_Array(gSASc, rcode, "F128_DATE", i))
      
      sLast_price = SASDGetValue_Array(gSASc, rcode, "LATEST_LOWER", i)
      mLAST_PRICE(i + 1) = sLast_price

      sLast_price_novat = SASDGetValue_Array(gSASc, rcode, "LATEST_LOWER_NOVAT", i)
      mLAST_PRICE_NOVAT(i + 1) = sLast_price_novat
      
      If cboVAT.listindex = 0 Then
         If Trim$(sLast_price) <> "" Then
            pData(CONST_EX1_LAST_PRICE) = Format_Number(sLast_price, 2, True)
         Else
            pData(CONST_EX1_LAST_PRICE) = ""
         End If

         If Trim$(sLast_price_novat) <> "" Then
            pData(CONST_EX1_LAST_PRICE_NOVAT) = Format_Number(sLast_price_novat, 2, True)
         Else
            pData(CONST_EX1_LAST_PRICE_NOVAT) = ""
         End If
      Else
         If Trim$(sLast_price) <> "" Then
            pData(CONST_EX1_LAST_PRICE) = Format_Number(sLast_price_novat, 2, True)
         Else
            pData(CONST_EX1_LAST_PRICE) = ""
         End If

         If Trim$(sLast_price_novat) <> "" Then
            pData(CONST_EX1_LAST_PRICE_NOVAT) = Format_Number(sLast_price_novat, 2, True)
         Else
            pData(CONST_EX1_LAST_PRICE_NOVAT) = ""
         End If
      End If

      If pData(CONST_EX1_LAST_PRICE_DATE) = CONST_INITIAL_DATE And val(pData(CONST_EX1_LAST_PRICE)) = 0 Then
         pData(CONST_EX1_LAST_PRICE_DATE) = ""
         pData(CONST_EX1_LAST_PRICE) = ""
         pData(CONST_EX1_LAST_PRICE_NOVAT) = ""
      End If

      mCArray.Add pData
   Next
   mCGridEx.Rebind
   
   SmartTextBox7.Text = sF020_no

   Load_LstMultiF020_D = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Load_LstMultiF020_D")
   Err.Raise gErrhandler.LastErrNo, "Load_LstMultiF020_D", gErrhandler.LastErrMsg
End Function

Private Function Load_LstMultiF104_D() As Boolean
   Dim sPart_req_id As String
   Dim len_part_req_id As Long
   Dim pos As Long
   Dim buf_part_req_id As String
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sF104_id As String
   Dim sF104_NO As String
   Dim i As Long
   Dim lngRowCount As Long
   Dim mServiceName As String
   Dim pData() As String

   Dim sLast_price As String
   Dim sLast_price_novat As String
   Dim sF101_Date  As String
   
   Dim pMsg As String
   Dim pMsgDetail As String

   Load_LstMultiF104_D = False
   Call ClearField(3)
   SmartTextBox7.Text = ""
   mCArray3.Clear
   mCArray.Clear
   mCGridEx.DataClear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   lngRowCount = 0

   For i = 1 To mcArrayF104_Right.ItemCount
      If i <> 1 Then sF104_NO = sF104_NO & " , "
      sF104_NO = sF104_NO & Trim$(mcArrayF104_Right.data(i, CONST_F104_RIGHT_NO))
   
      sF104_id = Trim$(mcArrayF104_Right.data(i, CONST_F104_RIGHT_ID))
      If Not SASDAddVar_Array(gSASc, pSASD, "F104_ID", CStr(sF104_id), lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   Next
   SmartTextBox7.Text = sF104_NO
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INITIAL_DATE", DateDMY2YMD(CONST_INITIAL_DATE)) Then GoTo BEFORE_EXIT
   If mskDate(0).Text = gConstMskDate Then
      sF101_Date = DateDMY2YMD(Left$(GetServerUserDate(), 10))
   Else
      sF101_Date = DateDMY2YMD(mskDate(0).Text)
   End If
   If Not SASDAddVar(gSASc, pSASD, "F101_DATE", sF101_Date) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E6_LstMultiF104_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")

   If val(sData) = RET_DATA_NOT_FOUND Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(No_Data_Found), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      gDetail = pMsg
      Call GetResMsg(0, GetMsg(Load_Data_Fail, pMsgDetail), pMsg, vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_DUPLICATE_DATA Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & "เลขที่"), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount_OVERORG = 0
   Rowcount_PRIVATE = 0
   Rowcount_INTORG = val(sData)
   
   ReDim pData(CONST_EX1_COL_COUNT - 1) As String
   For i = 0 To mcArrayF104_Right.ItemCount - 1

      pData(CONST_EX1_F101_ID) = SASDGetValue_Array(gSASc, rcode, "PART_REQ_ID", i)
   
      mCArray3.Add pData

   Next

   ReDim pData(CONST_EX1_COL_COUNT - 1) As String
   mTot_quotation_price = ""

   ReDim mLAST_PRICE(Rowcount_INTORG) As String
   ReDim mLAST_PRICE_NOVAT(Rowcount_INTORG) As String
   mLAST_PRICE_ROW_COUNT = Rowcount_INTORG

   For i = 0 To Rowcount_INTORG - 1
      pData(CONST_EX1_SEQ) = i + 1
      pData(CONST_EX1_NO) = SASDGetValue_Array(gSASc, rcode, "PART_ORDER", i)
      pData(CONST_EX1_PART_ID) = SASDGetValue_Array(gSASc, rcode, "PART_ID", i)
      pData(CONST_EX1_PART_CODE) = SASDGetValue_Array(gSASc, rcode, "PART_CODE", i)
      pData(CONST_EX1_PART_NAME) = SASDGetValue_Array(gSASc, rcode, "PART_NAME", i)
      pData(CONST_EX1_MAKE_ID) = SASDGetValue_Array(gSASc, rcode, "MAKE_ID", i)
      pData(CONST_EX1_MAKE_CODE) = SASDGetValue_Array(gSASc, rcode, "MAKE_CODE", i)
      pData(CONST_EX1_MAKE_NAME) = SASDGetValue_Array(gSASc, rcode, "MAKE_NAME", i)
      pData(CONST_EX1_UNIT_ID) = val(SASDGetValue_Array(gSASc, rcode, "UNIT_ID", i))
      pData(CONST_EX1_UNIT_CODE) = val(SASDGetValue_Array(gSASc, rcode, "UNIT_CODE", i))
      pData(CONST_EX1_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, rcode, "UNIT_SHORT_NAME", i)
      pData(CONST_EX1_QUANTITY_NEW) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY_NEW", i), 0, True)
      pData(CONST_EX1_QUANTITY) = Format_Number(SASDGetValue_Array(gSASc, rcode, "QUANTITY", i), 0, True)
      pData(CONST_EX1_AVAILABLE_STOCK) = SASDGetValue_Array(gSASc, rcode, "AVAILABLE_STOCK", i)
      pData(CONST_EX1_LAST_PRICE_DATE) = ThaiDate(SASDGetValue_Array(gSASc, rcode, "F128_DATE", i))

      sLast_price = SASDGetValue_Array(gSASc, rcode, "LATEST_LOWER", i)
      mLAST_PRICE(i + 1) = sLast_price
   
      sLast_price_novat = SASDGetValue_Array(gSASc, rcode, "LATEST_LOWER_NOVAT", i)
      mLAST_PRICE_NOVAT(i + 1) = sLast_price_novat

      If cboVAT.listindex = 0 Then
         If Trim$(sLast_price) <> "" Then
            pData(CONST_EX1_LAST_PRICE) = Format_Number(sLast_price, 2, True)
         Else
            pData(CONST_EX1_LAST_PRICE) = ""
         End If

         If Trim$(sLast_price_novat) <> "" Then
            pData(CONST_EX1_LAST_PRICE_NOVAT) = Format_Number(sLast_price_novat, 2, True)
         Else
            pData(CONST_EX1_LAST_PRICE_NOVAT) = ""
         End If
      Else
         If Trim$(sLast_price) <> "" Then
            pData(CONST_EX1_LAST_PRICE) = Format_Number(sLast_price_novat, 2, True)
         Else
            pData(CONST_EX1_LAST_PRICE) = ""
         End If

         If Trim$(sLast_price_novat) <> "" Then
            pData(CONST_EX1_LAST_PRICE_NOVAT) = Format_Number(sLast_price_novat, 2, True)
         Else
            pData(CONST_EX1_LAST_PRICE_NOVAT) = ""
         End If
      End If

      If pData(CONST_EX1_LAST_PRICE_DATE) = CONST_INITIAL_DATE And val(pData(CONST_EX1_LAST_PRICE)) = 0 Then
         pData(CONST_EX1_LAST_PRICE_DATE) = ""
         pData(CONST_EX1_LAST_PRICE) = ""
         pData(CONST_EX1_LAST_PRICE_NOVAT) = ""
      End If

      mCArray.Add pData
   Next
   mCGridEx.Rebind

   Load_LstMultiF104_D = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Load_LstMultiF104_D")
   Err.Raise gErrhandler.LastErrNo, "Load_LstMultiF104_D", gErrhandler.LastErrMsg
End Function

Private Sub OrderSeqEx2()
   On Error GoTo ErrHandle
   Dim i As Long

   For i = 1 To mCArray2.ItemCount
      mCArray2.data(i, CONST_EX2_NO) = i
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub PutData()
   On Error GoTo ErrHandle
   Dim strTEMP As String
   If mCArray.ItemCount > 0 Then
      txtPart_no.Text = Trim$(mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_PART_CODE))
      txtPart_name.Text = Trim$(mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_PART_NAME))
      txtMake_code.Text = Trim$(mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_MAKE_CODE))
      txtMake_name.Text = Trim$(mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_MAKE_NAME))
      txtAmount.Text = Trim$(mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_QUANTITY_NEW))
      If mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_QUOTATION_PRICE) <> "" Then
         txtQuotation.Text = mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_QUOTATION_PRICE)
      Else
         If cboVAT.listindex = 0 Then
            txtQuotation.Text = mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_LAST_PRICE)
         Else
            txtQuotation.Text = mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_EX1_LAST_PRICE)
         End If
      End If
      If (Trim$(txtAmount.Text) = "" Or Trim$(txtQuotation.Text) = "") Then
         txtSumQuotationPrice.Text = ""
      Else
         txtSumQuotationPrice.Text = Format_Number(CStr(CDbl_EX(txtAmount.Text) * CDbl_EX(txtQuotation.Text)), 2, True)
      End If
   
      If cboVAT.listindex = 0 Then
         txtTotQuotationPrice.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
         txtTOT_AMOUNT_NOVAT.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
      ElseIf cboVAT.listindex = 1 Then
         txtTotQuotationPrice.Text = Format_Number(CDbl_EX(mTot_quotation_price) + ((CDbl_EX(mTot_quotation_price) * CDbl_EX(Trim$(txtVAT.Text))) / 100), 2, True)
         txtTOT_AMOUNT_NOVAT.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
      ElseIf cboVAT.listindex = 2 Then
         txtTotQuotationPrice.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
         txtTOT_AMOUNT_NOVAT.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
      End If
   
      If mScreenMasterMode.Mode <> Initial Then
      End If
   End If
   If mCArray2.ItemCount > 0 Then
      SmartTextBox3.Text = Trim$(mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_UNIT))
      If Len(Trim$(mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_DOH_NO))) > 0 Then
         MskDoh_id.Text = Trim$(mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_DOH_NO))
      Else
'         MskDoh_id.Text = gConstMachineFormat9
            
        If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
           MskDoh_id.Mask = gConstMachineMask9
        Else ' นอกเงินทุน
           MskDoh_id.Mask = gConstMachineMask8
        End If
      End If
      
      SmartTextBox1.Text = Trim$(mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_DESPRIPTION))
      SmartTextBox2.Text = Trim$(mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_QUANTITY))
      strTEMP = Trim$(mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_PRICE))
      If strTEMP = "" Then
         SmartTextBox4.Text = ""
      Else
         SmartTextBox4.Text = Format_Number(strTEMP, 2, True)
      End If
      SmartTextBox5.Text = Trim$(mCArray2.data(GrdEX2.RowIndex(GrdEX2.row), CONST_EX2_TOT_PRICE))
      
      If cboVAT.listindex = 0 Then
         SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
      ElseIf cboVAT.listindex = 1 Then
         SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2) + ((CDbl_EX(mTot_quotation_price_ex2) * CDbl_EX(Trim$(txtVAT.Text))) / 100), 2, True)
         txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
      ElseIf cboVAT.listindex = 2 Then
         SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
      End If
   
      If mScreenMasterMode.Mode <> Initial Then
         'do nothing
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub ReArrangeFrame()
   On Error GoTo ErrHandle

   Frame4.Top = TOP_TWIP
   Frame4.Left = LEFT_TWIP
   
   Frame8.Top = TOP_TWIP
   Frame8.Left = LEFT_TWIP
   
   fraLongName.Top = TOP_TWIP
   fraLongName.Left = LEFT_TWIP
   
   Frame11.Top = TOP_TWIP
   Frame11.Left = LEFT_TWIP
   
   FrameREMARK.Top = TOP_TWIP
   FrameREMARK.Left = LEFT_TWIP
   
   Frame3.Top = TOP_TWIP
   Frame3.Left = LEFT_TWIP
   
   Frame10.Top = TOP_TWIP
   Frame10.Left = LEFT_TWIP

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReArrangeFrame")
   Err.Raise gErrhandler.LastErrNo, "ReArrangeFrame", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUp020()
   On Error GoTo ErrHandle
   Dim Errcode As Long
   Dim FrmPopUp As frmEMSS621
   Dim sCode As String
   Dim strF020_ID As String
   Dim strF020_NO As String

   Set FrmPopUp = New frmEMSS621
   Load FrmPopUp
   
   If cboProcureType.listindex = 0 Then
      FrmPopUp.L_Req_type = gFlagForRepair.Repair
   ElseIf cboProcureType.listindex = 1 Then
      FrmPopUp.L_Req_type = gFlagForRepair.Stock
      FrmPopUp.L_Stock_type = FLAG_STOCK_TYPE_E7
   ElseIf cboProcureType.listindex = 2 Then
      FrmPopUp.L_Req_type = gFlagForRepair.Stock
      FrmPopUp.L_Stock_type = FLAG_STOCK_TYPE_LUBRICATE
   ElseIf cboProcureType.listindex = 3 Then
      FrmPopUp.L_Req_type = gFlagForRepair.Private
   End If

   FrmPopUp.L_Screen = SCREEN_ID
   FrmPopUp.Show vbModal
   If FrmPopUp.gConfirm Then
      Call ClearField(3)
      mCArray.Clear
      mCArray2.Clear
      mCGridEx.DataClear
      mCGridEx2.DataClear
      
      strF020_ID = Trim$(sCode)
      strF020_NO = Trim$(SmartTextBox7.Text)
      sCode = FrmPopUp.gF020_id
      Unload FrmPopUp
      SmartTextBox7.Text = FrmPopUp.gF020_no
      
      mLock.LockUI
      If Not Load_LstF020_D(Errcode, sCode) Then
         sCode = strF020_ID
         SmartTextBox7.Text = strF020_NO
         If txtf101_no.Enabled Then
            mLock.UnlockUI
            txtf101_no.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   
      cboProcureType.Enabled = False
      Option1(0).Visible = True
      Option1(0).Enabled = False
      Option1(2).Visible = True
      Option1(2).Enabled = False
      
      Call PutData
      Frame6.Visible = True
      mLock.UnlockUI
      txtQuotation.SetFocus
   Else
      Unload FrmPopUp
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUp020")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUp020", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUp101()
   On Error GoTo ErrHandle
   Dim sF101_NO As String
   Dim Errcode As Long
   Dim FrmPopUp As frmEMSS622

   Set FrmPopUp = New frmEMSS622
   Load FrmPopUp
   FrmPopUp.Show vbModal
   If FrmPopUp.gConfirm Then
      Call ClearField(0)
      mCArray.Clear
      mCArray2.Clear
      mCGridEx.DataClear
      mCGridEx2.DataClear
   
      sF101_NO = FrmPopUp.gF101_NO
      Unload FrmPopUp
      txtf101_no.Locked = False
      
      If Not LoadData(Errcode, sF101_NO) Then
         mLock.UnlockUI
         txtf101_no.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      mScreenMasterMode.Mode = Ready
   
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
   
      Call PutData
   Else
      Unload FrmPopUp
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUp101")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUp101", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpEa2()
   On Error GoTo ErrHandle
   Dim Errcode As Long
   Dim FrmPopUp As frmEMSS636
   Dim sCode() As String
   Dim i As Integer
   Dim refDocNo As String

   Set FrmPopUp = New frmEMSS636
   Load FrmPopUp
   FrmPopUp.L_Status = "N"
   FrmPopUp.Show vbModal
   If FrmPopUp.gConfirm Then
      Call ClearField(3)
      mCArray.Clear
      mCArray2.Clear
      mCGridEx.DataClear
      mCGridEx2.DataClear
'      sCode = FrmPopUp.gService_Private_Id
      Dim selectList As CgrdArray
      ReDim sCode(0)
      Set selectList = FrmPopUp.gSelectList
      For i = 1 To selectList.ItemCount
         refDocNo = refDocNo & ", " & selectList.data(i, FrmPopUp.gColIndex_DOC_NO)
         ReDim Preserve sCode(i - 1)
         sCode(i - 1) = selectList.data(i, FrmPopUp.gColIndex_SERVICE_PRVATE_ID)
      Next
'      mService_Private_Id = selectList.data(GrdEX1.RowIndex(GrdEX1.row), CONST_SERVICE_PRVATE_ID)
'      mDOC_NO = mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_DOC_NO)
'      mStart_Date = mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_START_DATE)
'      mSTATUS = mCArray.data(GrdEX1.RowIndex(GrdEX1.row), CONST_STATUS)
      If Len(refDocNo) > 2 Then
         refDocNo = Trim$(Mid$(refDocNo, 2, Len(refDocNo) - 1))
      End If
      
      'SmartTextBox7.Text = FrmPopUp.gDOC_NO
      SmartTextBox7.Text = refDocNo
      Unload FrmPopUp
      If Not Load_LstEa2_D(Errcode, sCode, selectList.ItemCount) Then GoTo BEFORE_EXIT
      cboProcureType.Enabled = False
      Option1(0).Visible = False
      Option1(0).Enabled = False
      Option1(2).Visible = False
      Option1(2).Enabled = False

      Call PutData

      SmartTextBox1.Locked = False
      SmartTextBox2.Locked = False
      SmartTextBox3.Locked = False
      SmartTextBox4.Locked = False
      'Command1(0).Visible = True
      'Command1(0).Enabled = True
      Command1(1).Visible = True
      Command1(1).Enabled = True
      'Command1(2).Visible = True
      'Command1(2).Enabled = True
      Command1(3).Visible = False
      Command1(4).Visible = False

      Frame2.Visible = True
      mLock.UnlockUI
      SmartTextBox3.SetFocus
   Else
      Unload FrmPopUp
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpEa2")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpEa2", gErrhandler.LastErrMsg
End Sub

Private Function UpdateF101AccStatus() As Boolean
   On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim strServiceOption As String
   Dim strF101ID As String
   Dim strOrgID As String
   Dim strBudgetType As String
   Dim strReqStatus As String

   UpdateF101AccStatus = False
   
   strServiceName = "E6_UpdF101AccStatus"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   strServiceOption = mServiceOption
   strF101ID = mStack.F101_ID
   strOrgID = gUser.Org_ID
   strBudgetType = gCurrBudgetType
   strReqStatus = REQ_STATUS_REQUEST_RESERVE
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "F101_ID", strF101ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", strBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REQ_STATUS", strReqStatus) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateF101AccStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF101AccStatus")
   Err.Raise gErrhandler.LastErrNo, "UpdateF101AccStatus", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sF101_ID As String
   Dim sF101_NO As String
   Dim sF101_Date As String
   Dim sDOH_ID As String
   Dim sPart_req_id As String
   Dim sF020_id As String
   Dim sSERVICE_PRIVATE_ID As String
   Dim sSeqNo As String
   Dim sDohNo As String
   Dim sUNIT_ID As String
   Dim sPART_ID As String
   Dim sPart_code As String
   Dim sQuantity_new As String
   Dim sLAST_PRICE_DATE As String
   Dim sLast_price As String
   Dim sQuotation_price As String
   Dim sDESCRIPTION As String
   Dim sUNIT As String
   Dim sQUANTITY As String
   Dim sAvailable  As String
   Dim sPrice As String
   Dim sSubject As String
   Dim sInform As String
   Dim sReason As String
   Dim strProcureMethod As String
   Dim sREQ_TYPE As String
   Dim sProcure_type As String
   Dim sProcure_method As String
   Dim sProcure_reason As String
   Dim sExpectprice As String
   Dim sFinishdate As String
   Dim sExpectDateType As String
   Dim sCommittee1_name As String
   Dim sCommittee1_pos As String
   Dim sCommittee1_res As String
   Dim sCommittee2_name As String
   Dim sCommittee2_pos As String
   Dim sCommittee2_res As String
   Dim sCommittee3_name As String
   Dim sCommittee3_pos As String
   Dim sCommittee3_res As String
   Dim sCommittee4_name As String
   Dim sCommittee4_pos As String
   Dim sCommittee5_name As String
   Dim sCommittee5_pos As String
   Dim sCommittee6_name As String
   Dim sCommittee6_pos As String
   Dim sCommittee7_name As String
   Dim sCommittee7_pos As String
   Dim sCommittee8_name As String
   Dim sCommittee8_pos As String
   Dim sCommittee9_name As String
   Dim sCommittee9_pos As String
   Dim sTot_List As String
   Dim sTot_price As String
   Dim sPART_ORDER As String
   Dim i As Long, lngRowCount As Long
   Dim mServiceName As String
   Dim msgthai As String
   Dim strTEMP As String
   Dim strNOVAT As String
   Dim strVat As String

   Dim proposeDate As String
   Dim controlBudgetDate As String
   Dim auditName As String
   Dim auditPos As String
   Dim auditDate As String
   Dim approveDate As String

   Update_ToDB = False
   sF101_ID = mStack.F101_ID
   sF101_NO = Trim$(txtf101_no.Text)
   sSubject = Trim$(txtSubject.Text)
   sF101_Date = Trim$(mskDate(0).Text)
   sInform = Trim$(txtInform.Text)
   sReason = Trim$(txtReason.Text)
   strProcureMethod = EncodeProcureMethod(cboProcureMethod.listindex)
      
   If Trim$(txtProcureReason.Text) <> "" Then
      sProcure_reason = Trim$(txtProcureReason.Text)
   End If
   If Trim$(txtExpectPrice.Text) <> "" Then
      sExpectprice = Format_Number(Trim$(txtExpectPrice.Text), 2, False)
   Else
      sExpectprice = Trim$(txtExpectPrice.Text)
   End If
   sFinishdate = Trim$(txtFinishDate.Text)
   sCommittee1_name = Trim$(cboCommitName1.Text)
   sCommittee1_pos = Trim$(txtCommitPosition1.Text)
   If Trim$(cboCommitName2.Text) <> "" Then
      sCommittee2_name = Trim$(cboCommitName2.Text)
      sCommittee2_pos = Trim$(txtCommitPosition2.Text)
   End If
   If Trim$(cboCommitName3.Text) <> "" Then
      sCommittee3_name = Trim$(cboCommitName3.Text)
      sCommittee3_pos = Trim$(txtCommitPosition3.Text)
   End If
   If Trim$(cboCommitName4.Text) <> "" Then
      sCommittee4_name = Trim$(cboCommitName4.Text)
      sCommittee4_pos = Trim$(txtCommitPosition4.Text)
   End If
   If Trim$(cboCommitName5.Text) <> "" Then
      sCommittee5_name = Trim$(cboCommitName5.Text)
      sCommittee5_pos = Trim$(txtCommitPosition5.Text)
   End If
   If Trim$(cboCommitName6.Text) <> "" Then
      sCommittee6_name = Trim$(cboCommitName6.Text)
      sCommittee6_pos = Trim$(txtCommitPosition6.Text)
   End If
   If Trim$(cboCommitName7.Text) <> "" Then
      sCommittee7_name = Trim$(cboCommitName7.Text)
      sCommittee7_pos = Trim$(txtCommitPosition7.Text)
   End If
   If Trim$(cboCommitName8.Text) <> "" Then
      sCommittee8_name = Trim$(cboCommitName8.Text)
      sCommittee8_pos = Trim$(txtCommitPosition8.Text)
   End If
   If Trim$(cboCommitName9.Text) <> "" Then
      sCommittee9_name = Trim$(cboCommitName9.Text)
      sCommittee9_pos = Trim$(txtCommitPosition9.Text)
   End If

   auditName = Trim$(cboAuditName.Text)
   auditPos = Trim$(txtAuditPos.Text)

   If mskDate(CONST_PROPOSE_DATE).Text <> gConstMskDate Then
      proposeDate = mskDate(CONST_PROPOSE_DATE).Text
   End If
   If mskDate(CONST_CTRL_BUDGET_DATE).Text <> gConstMskDate Then
      controlBudgetDate = mskDate(CONST_CTRL_BUDGET_DATE).Text
   End If
   If mskDate(CONST_AUDIT_DATE).Text <> gConstMskDate Then
      auditDate = mskDate(CONST_AUDIT_DATE).Text
   End If
   If mskDate(CONST_APPROVE_DATE).Text <> gConstMskDate Then
      approveDate = mskDate(CONST_APPROVE_DATE).Text
   End If
 
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "VAT_TYPE", Trim$(m602_VAT_TYPE)) Then GoTo BEFORE_EXIT
   If Trim$(txtVAT.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "VAT_RATE", Trim$(txtVAT.Text)) Then GoTo BEFORE_EXIT
   End If

   If m602_VAT_TYPE = "V" Then 'รวม VAT
      If cboProcureType.listindex = 3 Then 'เป็นจ้าง
         strVat = Trim$(SmartTextBox6.Text)
         strNOVAT = Format_Number((CDbl_EX(Trim$(SmartTextBox6.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(SmartTextBox6.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strNOVAT, 2, False)) Then GoTo BEFORE_EXIT
         strTEMP = Format_Number((CDbl_EX(strVat) - CDbl_EX(strNOVAT)), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", strTEMP) Then GoTo BEFORE_EXIT
      Else 'จัดซื้อ
         strVat = Trim$(txtTotQuotationPrice.Text)
         strNOVAT = Format_Number((CDbl_EX(Trim$(txtTotQuotationPrice.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(txtTotQuotationPrice.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strNOVAT, 2, False)) Then GoTo BEFORE_EXIT
         strTEMP = Format_Number((CDbl_EX(strVat) - CDbl_EX(strNOVAT)), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", strTEMP) Then GoTo BEFORE_EXIT
      End If
   ElseIf m602_VAT_TYPE = "E" Then
      If cboProcureType.listindex = 3 Then 'เป็นจ้าง
         strVat = Trim$(SmartTextBox6.Text)
         strNOVAT = Format_Number((CDbl_EX(Trim$(SmartTextBox6.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(SmartTextBox6.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strNOVAT, 2, False)) Then GoTo BEFORE_EXIT
         strTEMP = Format_Number((CDbl_EX(strVat) - CDbl_EX(strNOVAT)), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", strTEMP) Then GoTo BEFORE_EXIT
      Else 'จัดซื้อ
         strVat = Trim$(txtTotQuotationPrice.Text)
         strNOVAT = Format_Number((CDbl_EX(Trim$(txtTotQuotationPrice.Text)) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text))), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(txtTotQuotationPrice.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(strNOVAT, 2, False)) Then GoTo BEFORE_EXIT
         strTEMP = Format_Number((CDbl_EX(strVat) - CDbl_EX(strNOVAT)), 2, False)
         If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", strTEMP) Then GoTo BEFORE_EXIT
      End If
   ElseIf m602_VAT_TYPE = "N" Then
      If cboProcureType.listindex = 3 Then 'เป็นจ้าง
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(txtTOT_AMOUNT_NOVAT2.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(txtTOT_AMOUNT_NOVAT2.Text, 2, False)) Then GoTo BEFORE_EXIT
         strTEMP = "0.00"
         If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", strTEMP) Then GoTo BEFORE_EXIT
      Else 'จัดซื้อ
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT", Format_Number(Trim$(txtTOT_AMOUNT_NOVAT.Text), 2, False)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NOVAT", Format_Number(txtTOT_AMOUNT_NOVAT.Text, 2, False)) Then GoTo BEFORE_EXIT
         strTEMP = "0.00"
         If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", strTEMP) Then GoTo BEFORE_EXIT
      End If
   End If

   If Not SASDAddVar(gSASc, pSASD, "PROPOSE_NAME", Trim$(cboProposeName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PROPOSE_POS", Trim$(txtProposePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CONTROL_BUDGET_NAME", Trim$(cboControlBudgetName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CONTROL_BUDGET_POS", Trim$(txtControlBudgetPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_NAME", Trim$(cboApproveName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPROVE_POS", Trim$(txtApprovePos.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "REMARK1", Trim$(txtREMARK1.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK2", Trim$(txtREMARK2.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK3", Trim$(txtREMARK3.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK4", Trim$(txtREMARK4.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK5", Trim$(txtREMARK5.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "F101_ID", sF101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_NO", sF101_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_DATE", DateDMY2YMD(sF101_Date)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INFORM", sInform) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SUBJECT", sSubject) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REASON", sReason) Then GoTo BEFORE_EXIT

   If cboModule.listindex = 0 Then
      If Not SASDAddVar(gSASc, pSASD, "MODULE_PRICE", gModulePrice.PRICE) Then GoTo BEFORE_EXIT
   ElseIf cboModule.listindex = 1 Then
      If Not SASDAddVar(gSASc, pSASD, "MODULE_PRICE", gModulePrice.PriceAndQuality) Then GoTo BEFORE_EXIT
   End If
      
   If proposeDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PROPOSE_DATE", DateDMY2YMD(proposeDate)) Then GoTo BEFORE_EXIT
   End If

   If controlBudgetDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONTROL_BUDGET_DATE", DateDMY2YMD(controlBudgetDate)) Then GoTo BEFORE_EXIT
   End If

   If auditDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "AUDIT_DATE", DateDMY2YMD(auditDate)) Then GoTo BEFORE_EXIT
   End If

   If approveDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "APPROVE_DATE", DateDMY2YMD(approveDate)) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "AUDIT_NAME", auditName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AUDIT_POS", auditPos) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RECEIVE_CASE1_NAME", Trim$(cboReceiveCase1Name.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECEIVE_CASE1_POS", Trim$(txtReceiveCase1Pos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECEIVE_CASE2_NAME", Trim$(cboReceiveCase2Name.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RECEIVE_CASE2_POS", Trim$(txtReceiveCase2Pos.Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "PROCURE_METHOD", strProcureMethod) Then GoTo BEFORE_EXIT
   
   If Trim$(txtProcureReason.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PROCURE_REASON", sProcure_reason) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "EXPECT_PRICE", sExpectprice) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EXPECT_DATE", sFinishdate) Then GoTo BEFORE_EXIT
   If cboDay.listindex = 0 Then
      If Not SASDAddVar(gSASc, pSASD, "EXPECT_DATE_TYPE", gExpectDate.Working) Then GoTo BEFORE_EXIT
   ElseIf cboDay.listindex = 1 Then
      If Not SASDAddVar(gSASc, pSASD, "EXPECT_DATE_TYPE", gExpectDate.NonWorking) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_NAME", sCommittee1_name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_POS", sCommittee1_pos) Then GoTo BEFORE_EXIT
   If Combo2(0).listindex = 0 Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_RES", gCommittee_res.Chairman) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_NAME", sCommittee2_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_POS", sCommittee2_pos) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_RES", gCommittee_res.Committee) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_NAME", sCommittee3_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_POS", sCommittee3_pos) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_RES", gCommittee_res.Committee) Then GoTo BEFORE_EXIT
   ElseIf Combo2(0).listindex = 1 Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_RES", gCommittee_res.Operate) Then GoTo BEFORE_EXIT
   End If

   If sCommittee4_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_G1_NAME", sCommittee4_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_G1_POS", sCommittee4_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee5_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_G1_NAME", sCommittee5_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_G1_POS", sCommittee5_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee6_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_G1_NAME", sCommittee6_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_G1_POS", sCommittee6_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee7_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_G2_NAME", sCommittee7_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE1_G2_POS", sCommittee7_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee8_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_G2_NAME", sCommittee8_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE2_G2_POS", sCommittee8_pos) Then GoTo BEFORE_EXIT
   End If
   If sCommittee9_name <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_G2_NAME", sCommittee9_name) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "COMMITTEE3_G2_POS", sCommittee9_pos) Then GoTo BEFORE_EXIT
   End If

   If cboProcureType.listindex = 0 Then
      If Option1(0).value = True And Option1(2).value = False Then
         If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.IntOrg) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Repair) Then GoTo BEFORE_EXIT
      ElseIf Option1(0).value = False And Option1(2).value = True Then
         If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.OverOrg) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Repair) Then GoTo BEFORE_EXIT
      End If
   ElseIf cboProcureType.listindex = 1 Or cboProcureType.listindex = 2 Then
      If Option1(0).value = True And Option1(2).value = False Then
         If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.IntOrg) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Stock) Then GoTo BEFORE_EXIT
      ElseIf Option1(0).value = False And Option1(2).value = True Then
         If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.OverOrg) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Stock) Then GoTo BEFORE_EXIT
      End If
   ElseIf cboProcureType.listindex = 3 Then
      If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.Private) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gFlagForRepair.Private) Then GoTo BEFORE_EXIT
   End If

   mStack.Tot_price = ""
   mStack.Tot_lst = ""
   'Repair
   If cboProcureType.listindex = 0 Then
      lngRowCount = 0
      For i = 1 To mCArray.ItemCount
         sPART_ORDER = Trim$(mCArray.data(i, CONST_EX1_SEQ))
         sPART_ID = Trim$(mCArray.data(i, CONST_EX1_PART_ID))
         sUNIT_ID = Trim$(mCArray.data(i, CONST_EX1_UNIT_ID))
         sQUANTITY = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUANTITY)), 0, False)
         sQuantity_new = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUANTITY_NEW)), 0, False)
         sAvailable = Trim$(mCArray.data(i, CONST_EX1_AVAILABLE_STOCK))
         sLAST_PRICE_DATE = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_DATE))
'         If cboVAT.listindex = 0 Then 'รวม vat และเป็น จัดซื้อ
'            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE)) <> "" Then
'               sLast_price = Format_Number(mLAST_PRICE(i), 2, False)
'            Else
'               sLast_price = mLAST_PRICE(i)
'            End If
'         Else
'            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT)) <> "" Then
'               sLast_price = Format_Number(mLAST_PRICE_NOVAT(i), 2, False)
'            Else
'               sLast_price = mLAST_PRICE_NOVAT(i)
'            End If
'         End If

         If cboVAT.listindex = 0 Then 'รวม vat และเป็น จัดซื้อ
            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE)) <> "" Then
               sLast_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE)), 2, False)
            Else
               sLast_price = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE))
            End If
         Else
            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT)) <> "" Then
               sLast_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT)), 2, False)
            Else
               sLast_price = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT))
            End If
         End If

         If Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE)) <> "" Then
            sQuotation_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE)), 2, False)
         Else
            sQuotation_price = Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE))
         End If
         If Not SASDAddVar_Array(gSASc, pSASD, "F101_ORDER_N", sPART_ORDER, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", sPART_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", sUNIT_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY_NEW", sQuantity_new, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "AVAILABLE_STOCK", sAvailable, lngRowCount) Then GoTo BEFORE_EXIT
         If sLAST_PRICE_DATE <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "LAST_PRICE_DATE", DateDMY2YMD(sLAST_PRICE_DATE), lngRowCount) Then GoTo BEFORE_EXIT
         End If
         If sLast_price <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "LAST_PRICE", sLast_price, lngRowCount) Then GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, pSASD, "QUOTATION_PRICE", sQuotation_price, lngRowCount) Then GoTo BEFORE_EXIT
         lngRowCount = lngRowCount + 1
      
         mStack.Tot_price = val(mStack.Tot_price) + (val(sQuotation_price) * val(sQUANTITY))
      Next
      If Option1(0).value = True Then
         If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_INTORG", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
      ElseIf Option1(2).value = True Then
         If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_OVERORG", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
      End If
   End If

   'Stock
   If cboProcureType.listindex = 1 Or cboProcureType.listindex = 2 Then
      lngRowCount = 0
      For i = 1 To mCArray.ItemCount
         sPART_ORDER = Trim$(mCArray.data(i, CONST_EX1_SEQ))
         sPART_ID = Trim$(mCArray.data(i, CONST_EX1_PART_ID))
         sPart_code = Trim$(mCArray.data(i, CONST_EX1_PART_CODE))
         sQUANTITY = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUANTITY)), 0, False)
         sAvailable = Trim$(mCArray.data(i, CONST_EX1_AVAILABLE_STOCK))
         sUNIT_ID = Trim$(mCArray.data(i, CONST_EX1_UNIT_ID))
         sQuantity_new = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUANTITY_NEW)), 0, False)
         sLAST_PRICE_DATE = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_DATE))
      
         If cboVAT.listindex = 0 Then 'รวม vat และเป็น จัดซื้อ
            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE)) <> "" Then
               sLast_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE)), 2, False)
            Else
               sLast_price = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE))
            End If
         Else
            If Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT)) <> "" Then
               sLast_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT)), 2, False)
            Else
               sLast_price = Trim$(mCArray.data(i, CONST_EX1_LAST_PRICE_NOVAT))
            End If
         End If

         If Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE)) <> "" Then
            sQuotation_price = Format_Number(Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE)), 2, False)
         Else
            sQuotation_price = Trim$(mCArray.data(i, CONST_EX1_QUOTATION_PRICE))
         End If
         If Not SASDAddVar_Array(gSASc, pSASD, "F101_ORDER_N", sPART_ORDER, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", sPART_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_CODE", sPart_code, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "AVAILABLE_STOCK", sAvailable, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", sUNIT_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY_NEW", sQuantity_new, lngRowCount) Then GoTo BEFORE_EXIT
         If sLAST_PRICE_DATE <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "LAST_PRICE_DATE", DateDMY2YMD(sLAST_PRICE_DATE), lngRowCount) Then GoTo BEFORE_EXIT
         End If
         If sLast_price <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "LAST_PRICE", sLast_price, lngRowCount) Then GoTo BEFORE_EXIT
         End If
         If sQuotation_price <> "" Then
            If Not SASDAddVar_Array(gSASc, pSASD, "QUOTATION_PRICE", sQuotation_price, lngRowCount) Then GoTo BEFORE_EXIT
         End If
         lngRowCount = lngRowCount + 1
      
         mStack.Tot_price = val(mStack.Tot_price) + (val(sQuotation_price) * val(sQUANTITY))
      Next
   
      If Option1(0).value = True Then
         If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_INTORG", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
      ElseIf Option1(2).value = True Then
         If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_OVERORG", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
      End If
   End If

   'Private
   If cboProcureType.listindex = 3 Then
      lngRowCount = 0
      For i = 1 To mCArray2.ItemCount
         sPART_ORDER = Trim$(mCArray2.data(i, CONST_EX2_SEQ))
         sDESCRIPTION = Trim$(mCArray2.data(i, CONST_EX2_DESPRIPTION))
         sUNIT = Trim$(mCArray2.data(i, CONST_EX2_UNIT))
         sQUANTITY = Format_Number(Trim$(mCArray2.data(i, CONST_EX2_QUANTITY)), , False)
         If Trim$(mCArray2.data(i, CONST_EX2_PRICE)) <> "" Then
            sPrice = Format_Number(Trim$(mCArray2.data(i, CONST_EX2_PRICE)), 2, False)
         Else
            sPrice = Trim$(mCArray2.data(i, CONST_EX2_PRICE))
         End If
         sDOH_ID = Trim$(mCArray2.data(1, CONST_EX2_DOH_ID))
         sSERVICE_PRIVATE_ID = Trim$(mCArray2.data(i, CONST_EX2_SERVICE_PRIVATE_ID))
         sSeqNo = Trim$(mCArray2.data(i, CONST_EX2_SEQ_NO))
         sDohNo = Trim$(Replace(mCArray2.data(i, CONST_EX2_DOH_NO), "-", ""))
         
         If Not SASDAddVar_Array(gSASc, pSASD, "F101_ORDER_N", sPART_ORDER, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DESCRIPTION", sDESCRIPTION, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "UNIT", sUNIT, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "PRICE", sPrice, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", sDOH_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "S_SERVICE_PRIVATE_ID", sSERVICE_PRIVATE_ID, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "SEQ_NO", sSeqNo, lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO", sDohNo, lngRowCount) Then GoTo BEFORE_EXIT
         
         lngRowCount = lngRowCount + 1
      
         mStack.Tot_price = val(mStack.Tot_price) + (val(sPrice) * val(sQUANTITY))
      Next
      If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_PRIVATE", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   End If
   mStack.Tot_lst = CStr(lngRowCount)

   If Not SASDAddVar(gSASc, pSASD, "TOT_LIST", mStack.Tot_lst) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "REQ_BG_STEP", IIf(GetReqBgStep() = True, "Y", "N")) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E6_UpdF101", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function ValidateComboOfficer() As Boolean
   On Error GoTo ErrHandle
   ValidateComboOfficer = False
   Dim IndexCbo As Integer
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   'Frame3
   Call cls.AddCombo(cboCommitName1)
   Call cls.AddCombo(cboCommitName2)
   Call cls.AddCombo(cboCommitName3)
   
   'Frame8
   Call cls.AddCombo(cboCommitName4)
   Call cls.AddCombo(cboCommitName5)
   Call cls.AddCombo(cboCommitName6)
      
   'Frame10
   Call cls.AddCombo(cboCommitName7)
   Call cls.AddCombo(cboCommitName8)
   Call cls.AddCombo(cboCommitName9)
   
   'FraLongName
   Call cls.AddCombo(cboProposeName)
   Call cls.AddCombo(cboControlBudgetName)
   Call cls.AddCombo(cboApproveName)
   Call cls.AddCombo(cboAuditName)
   
   'Frame11
   Call cls.AddCombo(cboReceiveCase1Name)
   Call cls.AddCombo(cboReceiveCase2Name)
     
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
   If Not CheckComboDuplicateName(cboProposeName.Text, _
      cboControlBudgetName.Text, _
      cboApproveName.Text, _
      cboAuditName.Text, " รายชื่อผู้ลงนาม ", IndexCbo) Then
      mLock.UnlockUI
      Call SetClickAllTab(TAB_LONGNAME)
      'Call SetSelectedAllTab(TAB_LONGNAME, True)
      'SmartTab1.Selected(TAB_LONGNAME) = True
      Select Case (IndexCbo)
         Case 1:
            cboProposeName.SetFocus
         Case 2:
            cboControlBudgetName.SetFocus
         Case 3:
            cboApproveName.SetFocus
         Case 4:
            cboAuditName.SetFocus
      End Select

      GoTo BEFORE_EXIT
   End If
   
   If Not CheckComboDuplicateName(cboCommitName1.Text, _
      cboCommitName2.Text, _
      cboCommitName3.Text, , " รายชื่อคณะกรรมการตรวจรับ ", IndexCbo) Then
      mLock.UnlockUI
      Call SetClickAllTab(TAB_COMMITEEE_RES)
      'Call SetSelectedAllTab(TAB_COMMITEEE_RES, True)
      'SmartTab1.Selected(TAB_COMMITEEE_RES) = True
      Select Case (IndexCbo)
         Case 1:
            cboCommitName1.SetFocus
            Call MsgBox(cboCommitName1.Parent)
         Case 2:
            cboCommitName2.SetFocus
         Case 3:
            cboCommitName3.SetFocus
      End Select

      GoTo BEFORE_EXIT
   End If
   
   If Not CheckComboDuplicateName(cboCommitName4.Text, _
      cboCommitName5.Text, _
      cboCommitName6.Text, , " รายชื่อคณะกรรมการประเมินฯ ", IndexCbo) Then
      mLock.UnlockUI
      Call SetClickAllTab(TAB_COMMITEEE_G1)
      'Call SetSelectedAllTab(TAB_COMMITEEE_G1, True)
      'SmartTab1.Selected(TAB_COMMITEEE_G1) = True
      Select Case (IndexCbo)
         Case 1:
            cboCommitName4.SetFocus
         Case 2:
            cboCommitName5.SetFocus
         Case 3:
            cboCommitName6.SetFocus
      End Select

      GoTo BEFORE_EXIT
   End If
   
   If Not CheckComboDuplicateName(cboReceiveCase1Name.Text, _
      cboReceiveCase2Name.Text, , , " รายชื่อ จนท. รับซองฯ ", IndexCbo) Then
      mLock.UnlockUI
      Call SetClickAllTab(TAB_JN)
      'Call SetSelectedAllTab(TAB_JN, True)
      'SmartTab1.Selected(TAB_JN) = True
      Select Case (IndexCbo)
         Case 1:
            cboReceiveCase1Name.SetFocus
         Case 2:
            cboReceiveCase2Name.SetFocus
      End Select

      GoTo BEFORE_EXIT
   End If
   
   If Not CheckComboDuplicateName(cboCommitName7.Text, _
      cboCommitName8.Text, _
      cboCommitName9.Text, , "รายชื่อ" & mMsgCommit, IndexCbo) Then
      mLock.UnlockUI
      Call SetClickAllTab(TAB_COMMITEEE_G2)
      'Call SetSelectedAllTab(TAB_COMMITEEE_G2, True)
      'SmartTab1.Selected(TAB_COMMITEEE_G2) = True
      Select Case (IndexCbo)
         Case 1:
            cboCommitName7.SetFocus
         Case 2:
            cboCommitName8.SetFocus
         Case 3:
            cboCommitName9.SetFocus
      End Select

      GoTo BEFORE_EXIT
   End If

   ValidateComboOfficer = True

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateComboOfficer")
   Err.Raise gErrhandler.LastErrNo, "ValidateComboOfficer", gErrhandler.LastErrMsg
End Function

Private Function Validate_CommitNamePos2(ByRef strHaveData As String) As Boolean
   On Error GoTo ErrHandle

   Validate_CommitNamePos2 = True

   If (Trim$(cboCommitName4.Text) = "" And _
      Trim$(cboCommitName5.Text) = "" And _
      Trim$(cboCommitName6.Text) = "" And _
      Trim$(txtCommitPosition4.Text) = "" And _
      Trim$(txtCommitPosition5.Text) = "" And _
      Trim$(txtCommitPosition6.Text) = "") Then
      strHaveData = "NONE"
      GoTo BEFORE_EXIT
   End If

   If (Trim$(cboCommitName4.Text) <> "" And _
      Trim$(cboCommitName5.Text) <> "" And _
      Trim$(cboCommitName6.Text) <> "" And _
      Trim$(txtCommitPosition4.Text) <> "" And _
      Trim$(txtCommitPosition5.Text) <> "" And _
      Trim$(txtCommitPosition6.Text) <> "") Then
      strHaveData = "ALL"
      GoTo BEFORE_EXIT
   End If

   strHaveData = "SOME"

   Validate_CommitNamePos2 = False

   MsgBox "กรุณากรอกข้อมูล คณะกรรมการประเมินราคากลาง ให้ครบก่อน", vbExclamation, MSG_TITLE_EXCLAMATION
   mLock.UnlockUI
   Call SetClickAllTab(TAB_COMMITEEE_G1)
   'Call SetSelectedAllTab(TAB_COMMITEEE_G1, True)
   'SmartTab1.Selected(TAB_COMMITEEE_G1) = True
   
   If Trim$(cboCommitName4.Text) = "" Then
      cboCommitName4.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCommitPosition4.Text) = "" Then
      txtCommitPosition4.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommitName5.Text) = "" Then
      cboCommitName5.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCommitPosition5.Text) = "" Then
      txtCommitPosition5.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommitName6.Text) = "" Then
      cboCommitName6.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCommitPosition6.Text) = "" Then
      txtCommitPosition6.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_CommitNamePos2")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function Validate_CommitNamePos3(ByRef strHaveData As String) As Boolean
   On Error GoTo ErrHandle

   Validate_CommitNamePos3 = True

   If (Trim$(cboCommitName7.Text) = "" And _
      Trim$(cboCommitName8.Text) = "" And _
      Trim$(cboCommitName9.Text) = "" And _
      Trim$(txtCommitPosition7.Text) = "" And _
      Trim$(txtCommitPosition8.Text) = "" And _
      Trim$(txtCommitPosition9.Text) = "") Then
      strHaveData = "NONE"
      GoTo BEFORE_EXIT
   End If

   If (Trim$(cboCommitName7.Text) <> "" And _
      Trim$(cboCommitName8.Text) <> "" And _
      Trim$(cboCommitName9.Text) <> "" And _
      Trim$(txtCommitPosition7.Text) <> "" And _
      Trim$(txtCommitPosition8.Text) <> "" And _
      Trim$(txtCommitPosition9.Text) <> "") Then
      strHaveData = "ALL"
      GoTo BEFORE_EXIT
   End If

   strHaveData = "SOME"

   Validate_CommitNamePos3 = False
   If cboProcureMethod.listindex = 3 Then
      MsgBox "กรุณากรอกข้อมูล " & mMsgCommit & "ให้ครบก่อน", vbExclamation, MSG_TITLE_EXCLAMATION
   Else
      MsgBox "กรุณากรอกข้อมูล " & mMsgCommit & "สอบราคา ให้ครบก่อน", vbExclamation, MSG_TITLE_EXCLAMATION
   End If
   'MsgBox "กรุณากรอกข้อมูล คณะกรรมการเปิดซองสอบราคา ให้ครบก่อน", vbExclamation, MSG_TITLE_EXCLAMATION
   mLock.UnlockUI
   Call SetClickAllTab(TAB_COMMITEEE_G2)
   'Call SetSelectedAllTab(TAB_COMMITEEE_G2, True)
   'SmartTab1.Selected(TAB_COMMITEEE_G2) = True
   
   If Trim$(cboCommitName7.Text) = "" Then
      cboCommitName7.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCommitPosition7.Text) = "" Then
      txtCommitPosition7.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommitName8.Text) = "" Then
      cboCommitName8.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCommitPosition8.Text) = "" Then
      txtCommitPosition8.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboCommitName9.Text) = "" Then
      cboCommitName9.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtCommitPosition9.Text) = "" Then
      txtCommitPosition9.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_CommitNamePos3")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function Validate_DataDataInGrid() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Validate_DataDataInGrid = False
   If mCArray.ItemCount > 0 Then
      For i = 1 To mCArray.ItemCount
         If mCArray.data(GrdEX1.RowIndex(i), CONST_EX1_QUOTATION_PRICE) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ราคาที่สืบทราบทุกรายการ     ให้ครบก่อน โดยกดปุ่มแก้ไขรายการก่อนที่จะบันทึก"), , vbExclamation, MSG_TITLE_INFORMATION)
            mLock.UnlockUI
            txtQuotation.SetFocus
            GoTo BEFORE_EXIT
         End If
         If mCArray.data(GrdEX1.RowIndex(i), CONST_EX1_TOT_QUOTATION_PRICE) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ราคาที่สืบทราบรวมทุกรายการ   ให้ครบก่อน โดยกดปุ่มแก้ไขรายการก่อนที่จะบันทึก"), , vbExclamation, MSG_TITLE_INFORMATION)
            mLock.UnlockUI
            txtQuotation.SetFocus
            GoTo BEFORE_EXIT
         End If
      Next i
   End If
   If mCArray2.ItemCount > 0 Then
   
      For i = 1 To mCArray2.ItemCount
         If mCArray2.data(GrdEX2.RowIndex(i), CONST_EX2_DESPRIPTION) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดพัสดุทุกรายการ   ให้ครบก่อน โดยกดปุ่มแก้ไขรายการก่อนที่จะบันทึก"), , vbExclamation, MSG_TITLE_INFORMATION)
            mLock.UnlockUI
            GrdEX2.row = i
         
            SmartTextBox1.SetFocus
            GoTo BEFORE_EXIT
         End If
      
         If mCArray2.data(GrdEX2.RowIndex(i), CONST_EX2_QUANTITY) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนทุกรายการ   ให้ครบก่อน โดยกดปุ่มแก้ไขรายการก่อนที่จะบันทึก"), , vbExclamation, MSG_TITLE_INFORMATION)
            mLock.UnlockUI
            GrdEX2.row = i
            SmartTextBox2.SetFocus
            GoTo BEFORE_EXIT
         End If
      
         If mCArray2.data(GrdEX2.RowIndex(i), CONST_EX2_PRICE) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ราคาทุกรายการ   ให้ครบก่อน โดยกดปุ่มแก้ไขรายการก่อนที่จะบันทึก"), , vbExclamation, MSG_TITLE_INFORMATION)
            mLock.UnlockUI
            GrdEX2.row = i
            SmartTextBox4.SetFocus
            GoTo BEFORE_EXIT
         End If
         If mCArray2.data(GrdEX2.RowIndex(i), CONST_EX2_TOT_PRICE) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ราคาที่สืบทราบรวมทุกรายการ   ให้ครบก่อน โดยกดปุ่มแก้ไขรายการก่อนที่จะบันทึก"), , vbExclamation, MSG_TITLE_INFORMATION)
            mLock.UnlockUI
            GrdEX2.row = i
            SmartTextBox4.SetFocus
            GoTo BEFORE_EXIT
         End If
      Next i
   End If

   Validate_DataDataInGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DataDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataDataInGrid", gErrhandler.LastErrMsg
End Function

Private Function Validate_DataDetail(Index As Integer) As Boolean
   On Error GoTo ErrHandle
   Validate_DataDetail = False
   
   If Index = 1 Then
      If ((Frame2.Visible = True) And (SmartTextBox7.Text = "") And mScreenMasterMode.Mode = Add) Then
         Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ใบบันทึกงานซ่อม ก่อนดำเนินการทำเอกสารการจัดจ้าง"), , vbExclamation, MSG_TITLE_INFORMATION)
         mLock.UnlockUI
         cmd1(1).SetFocus
         GoTo BEFORE_EXIT
      ElseIf ((Frame6.Visible = True) And (SmartTextBox7.Text = "") And mScreenMasterMode.Mode = Add) Then
         Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ใบเบิก ก่อนดำเนินการทำเอกสารการจัดซื้อ"), , vbExclamation, MSG_TITLE_INFORMATION)
         mLock.UnlockUI
         cmd1(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      If Not Validate_Date(mskDate(0).Text, True, , "วันที่") Then
         Me.Enabled = True
         If mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If ((Frame2.Visible = True) And (SmartTextBox7.Text = "") And mScreenMasterMode.Mode = Add) Then
         Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ใบบันทึกงานซ่อม ก่อนดำเนินการทำเอกสารการจัดจ้าง"), , vbExclamation, MSG_TITLE_INFORMATION)
         mLock.UnlockUI
         cmd1(1).SetFocus
         GoTo BEFORE_EXIT
      ElseIf ((Frame6.Visible = True) And (SmartTextBox7.Text = "") And mScreenMasterMode.Mode = Add) Then
         Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ใบเบิก ก่อนดำเนินการทำเอกสารการจัดซื้อ"), , vbExclamation, MSG_TITLE_INFORMATION)
         mLock.UnlockUI
         cmd1(0).SetFocus
         GoTo BEFORE_EXIT
      Else
         If cboProcureType.listindex = 0 Or cboProcureType.listindex = 1 Or cboProcureType.listindex = 2 Then
            If Trim$(txtQuotation.Text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ราคาที่สืบทราบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtQuotation.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtQuotation.Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่สืบทราบ", " กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtQuotation.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Trim$(txtQuotation.Text) <> "" Then
               If Not CheckNumberFloating(txtQuotation.Text, gConstFormat_16Digit) Then
                  Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่สืบทราบ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtQuotation.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
         If cboProcureType.listindex = 3 Then
            If Trim$(SmartTextBox3.Text) <> "" Then
               If Len(Trim$(SmartTextBox3.Text)) > 10 Then
                  Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยนับ", " ห้ามระบุเกิน 10 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  SmartTextBox3.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
            If Trim$(SmartTextBox1.Text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblDesc.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               SmartTextBox1.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Len(Trim$(SmartTextBox1.Text)) > 250 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblDesc.Caption, " ห้ามระบุเกิน 100 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               SmartTextBox1.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Trim$(SmartTextBox2.Text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "จำนวน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               SmartTextBox2.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(SmartTextBox2.Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวน", " กรุณาระบุแต่ตัวเลขและไม่เกิน 6 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               SmartTextBox2.SetFocus
               GoTo BEFORE_EXIT
            End If
            If val(SmartTextBox2.Text) = 0 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวน", " กรุณาระบุค่ามากกว่า 0"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               SmartTextBox2.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Trim$(SmartTextBox4.Text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ราคาที่สืบทราบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               SmartTextBox4.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(SmartTextBox4.Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่สืบทราบ", " กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               SmartTextBox4.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Trim$(SmartTextBox4.Text) <> "" Then
               If Not CheckNumberFloating(SmartTextBox4.Text, gConstFormat_16Digit) Then
                  Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่สืบทราบ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  SmartTextBox4.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
      End If 'END CHECK FRAME
   End If
   Validate_DataDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DataDetail")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataDetail", gErrhandler.LastErrMsg
End Function

Private Function Validate_DataDoc_no() As Boolean
   On Error GoTo ErrHandle
   Validate_DataDoc_no = False
   If Trim$(txtf101_no.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ใบขอซื้อ/ขอจ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtf101_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtf101_no.Text)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เลขที่ใบขอซื้อ/ขอจ้าง", "ห้ามระบุเกิน 20 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtf101_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   Validate_DataDoc_no = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DataDoc_no")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataDoc_no", gErrhandler.LastErrMsg
End Function

Private Function Validate_DataMaster() As Boolean
   On Error GoTo ErrHandle
   Validate_DataMaster = False
   If ((Frame2.Visible = True) And (SmartTextBox7.Text = "") And mScreenMasterMode.Mode = Add) Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ใบบันทึกงานซ่อม ก่อนดำเนินการทำเอกสารการจัดจ้าง"), , vbExclamation, MSG_TITLE_INFORMATION)
      mLock.UnlockUI
      cmd1(1).SetFocus
      GoTo BEFORE_EXIT
   ElseIf ((Frame6.Visible = True) And (SmartTextBox7.Text = "" And mScreenMasterMode.Mode = Add)) Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ใบเบิก ก่อนดำเนินการทำเอกสารการจัดซื้อ"), , vbExclamation, MSG_TITLE_INFORMATION)
      mLock.UnlockUI
      cmd1(0).SetFocus
      GoTo BEFORE_EXIT
   Else
  
      If mScreenMasterMode.Mode = Initial Or mScreenMasterMode.Mode = Ready Then
         If Trim$(txtf101_no.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ใบขอซื้อ/ขอจ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtf101_no.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Len(Trim$(txtf101_no.Text)) > 20 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "เลขที่ใบขอซื้อ/ขอจ้าง", "ห้ามระบุเกิน 20 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtf101_no.SetFocus
            GoTo BEFORE_EXIT
         End If
      ElseIf mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
         If Trim$(txtf101_no.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ใบขอซื้อ/ขอจ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtf101_no.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Len(Trim$(txtf101_no.Text)) > 20 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "เลขที่ใบขอซื้อ/ขอจ้าง", "ห้ามระบุเกิน 20 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtf101_no.SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Validate_Date(mskDate(0).Text, True, , "วันที่ใบขอซื้อ/ขอจ้าง", , False) Then
            mLock.UnlockUI
            mskDate(0).Enabled = True
            mskDate(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Trim$(txtSubject.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เรื่องขออนุมัติซื้อ/จ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtSubject.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Trim$(txtVAT.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            If txtVAT.Enabled Then
               mLock.UnlockUI
               txtVAT.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not IsNumeric(Trim$(txtVAT.Text)) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            If txtVAT.Enabled Then
               mLock.UnlockUI
               txtVAT.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Len(Trim$(txtSubject.Text)) > 50 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "เรื่องขออนุมัติซื้อ/จ้าง", "ห้ามระบุเกิน 50 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtSubject.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Trim$(txtInform.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เรียน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtInform.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Len(Trim$(txtInform.Text)) > 50 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "เรียน", "ห้ามระบุเกิน 50 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtInform.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Trim$(txtReason.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เหตุผลที่ขออนุมัติซื้อ/จ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtReason.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Len(Trim$(txtReason.Text)) > 250 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "เหตุผลที่ขออนุมัติซื้อ/จ้าง", "ห้ามระบุเกิน 250 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtReason.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If cboModule.listindex < 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblModulePrice.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboModule.Enabled Then cboModule.SetFocus
            GoTo BEFORE_EXIT
         End If

         If Trim$(txtExpectPrice.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วงเงินที่จะซื้อ/จ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Frame3.Visible = False
            Frame4.Visible = True
            mLock.UnlockUI
            Call SetClickAllTab(TAB_MAIN)
            txtExpectPrice.SetFocus
            OLD_lCLICKED_TAB = TAB_MAIN
            GoTo BEFORE_EXIT
         End If
         If Not IsNumeric(txtExpectPrice.Text) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "วงเงินที่จะซื้อ / จ้าง", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Frame3.Visible = False
            Frame4.Visible = True
            mLock.UnlockUI
            Call SetClickAllTab(TAB_MAIN)
            txtExpectPrice.SetFocus
            OLD_lCLICKED_TAB = TAB_MAIN
            GoTo BEFORE_EXIT
         End If
         
         If Trim$(txtExpectPrice.Text) <> "" Then
            If Not CheckNumberFloating(txtExpectPrice.Text, gConstFormat_14Digit) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "วงเงินที่จะซื้อ / จ้าง", " [ตัวเลขทศนิยม 12,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = False
               Frame4.Visible = True
               mLock.UnlockUI
               Call SetClickAllTab(TAB_MAIN)
               txtExpectPrice.SetFocus
               OLD_lCLICKED_TAB = TAB_MAIN
               GoTo BEFORE_EXIT
            End If

            If val(txtExpectPrice.Text) = 0 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "วงเงินที่จะซื้อ / จ้าง", " ต้องมากกว่าศูนย์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = False
               Frame4.Visible = True
               mLock.UnlockUI
               Call SetClickAllTab(TAB_MAIN)
               txtExpectPrice.SetFocus
               OLD_lCLICKED_TAB = TAB_MAIN
               GoTo BEFORE_EXIT
            End If
         End If

         If Trim$(txtFinishDate.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่กำหนดให้แล้วเสร็จ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            Frame3.Visible = False
            Frame4.Visible = True
            Call SetClickAllTab(TAB_MAIN)
            'SmartTab1.Click_Tab (TAB_MAIN)
            txtFinishDate.SetFocus
            OLD_lCLICKED_TAB = TAB_MAIN
            GoTo BEFORE_EXIT
         End If
         If Not IsNumeric(txtFinishDate.Text) Or Len(Trim$(txtFinishDate.Text)) > 3 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่กำหนดให้แล้วเสร็จ", "        กรุณาระบุแต่ตัวเลขและไม่เกิน 3 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Frame3.Visible = False
            Frame4.Visible = True
            mLock.UnlockUI
            Call SetClickAllTab(TAB_MAIN)
            'SmartTab1.Click_Tab (TAB_MAIN)
            txtFinishDate.SetFocus
            OLD_lCLICKED_TAB = TAB_MAIN
            GoTo BEFORE_EXIT
         End If
         If Trim$(cboCommitName1.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อกรรมการคนที่1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Frame3.Visible = True
            Frame4.Visible = False
            mLock.UnlockUI
            Call SetClickAllTab(TAB_COMMITEEE_RES)
            'SmartTab1.Click_Tab TAB_COMMITEEE_RES
            cboCommitName1.SetFocus
            OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
            GoTo BEFORE_EXIT
         End If
         If Len(Trim$(cboCommitName1.Text)) > 100 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ชื่อกรรมการคนที่1", "ห้ามระบุเกิน 100 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Frame3.Visible = True
            Frame4.Visible = False
            mLock.UnlockUI
            Call SetClickAllTab(TAB_COMMITEEE_RES)
            'SmartTab1.Click_Tab TAB_COMMITEEE_RES
            cboCommitName1.SetFocus
            OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
            GoTo BEFORE_EXIT
         End If
         If Trim$(txtCommitPosition1.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการคนที่1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Frame3.Visible = True
            Frame4.Visible = False
            mLock.UnlockUI
            Call SetClickAllTab(TAB_COMMITEEE_RES)
            'SmartTab1.Click_Tab TAB_COMMITEEE_RES
            txtCommitPosition1.SetFocus
            OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
            GoTo BEFORE_EXIT
         End If
         If Len(Trim$(txtCommitPosition1.Text)) > 100 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ตำแหน่งกรรมการคนที่1", "ห้ามระบุเกิน 100 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Frame3.Visible = True
            Frame4.Visible = False
            mLock.UnlockUI
            Call SetClickAllTab(TAB_COMMITEEE_RES)
            'SmartTab1.Click_Tab TAB_COMMITEEE_RES
            txtCommitPosition1.SetFocus
            OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
            GoTo BEFORE_EXIT
         End If
         If Combo2(0).listindex = 0 Then
            If Trim$(cboCommitName2.Text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อกรรมการคนที่2"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = True
               Frame4.Visible = False
               mLock.UnlockUI
               Call SetClickAllTab(TAB_COMMITEEE_RES)
               'SmartTab1.Click_Tab TAB_COMMITEEE_RES
               cboCommitName2.SetFocus
               OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
               GoTo BEFORE_EXIT
            End If
            If Len(Trim$(cboCommitName2.Text)) > 100 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ชื่อกรรมการคนที่2", "ห้ามระบุเกิน 100 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = True
               Frame4.Visible = False
               mLock.UnlockUI
               Call SetClickAllTab(TAB_COMMITEEE_RES)
               'SmartTab1.Click_Tab TAB_COMMITEEE_RES
               cboCommitName2.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Trim$(txtCommitPosition2.Text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการคนที่2"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = True
               Frame4.Visible = False
               mLock.UnlockUI
               Call SetClickAllTab(TAB_COMMITEEE_RES)
               'SmartTab1.Click_Tab TAB_COMMITEEE_RES
               txtCommitPosition2.SetFocus
               OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
               GoTo BEFORE_EXIT
            End If
            If Len(Trim$(txtCommitPosition2.Text)) > 100 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ตำแหน่งกรรมการคนที่2", "ห้ามระบุเกิน 100 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = True
               Frame4.Visible = False
               mLock.UnlockUI
               Call SetClickAllTab(TAB_COMMITEEE_RES)
               'SmartTab1.Click_Tab TAB_COMMITEEE_RES
               txtCommitPosition2.SetFocus
               OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
               GoTo BEFORE_EXIT
            End If
         End If
         If Combo2(0).listindex = 0 Then
            If Trim$(cboCommitName3.Text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อกรรมการคนที่3"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = True
               Frame4.Visible = False
               mLock.UnlockUI
               Call SetClickAllTab(TAB_COMMITEEE_RES)
               'SmartTab1.Click_Tab TAB_COMMITEEE_RES
               cboCommitName3.SetFocus
               OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
               GoTo BEFORE_EXIT
            End If
            If Len(Trim$(cboCommitName3.Text)) > 100 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ชื่อกรรมการคนที่3", "ห้ามระบุเกิน 100 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = True
               Frame4.Visible = False
               mLock.UnlockUI
               Call SetClickAllTab(TAB_COMMITEEE_RES)
               'SmartTab1.Click_Tab TAB_COMMITEEE_RES
               cboCommitName3.SetFocus
               OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
               GoTo BEFORE_EXIT
            End If
            If Trim$(txtCommitPosition3.Text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการคนที่3"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = True
               Frame4.Visible = False
               mLock.UnlockUI
               Call SetClickAllTab(TAB_COMMITEEE_RES)
               'SmartTab1.Click_Tab TAB_COMMITEEE_RES
               txtCommitPosition3.SetFocus
               OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
               GoTo BEFORE_EXIT
            End If
            If Len(Trim$(txtCommitPosition3.Text)) > 100 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ตำแหน่งกรรมการคนที่3", "ห้ามระบุเกิน 100 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Frame3.Visible = True
               Frame4.Visible = False
               mLock.UnlockUI
               Call SetClickAllTab(TAB_COMMITEEE_RES)
               'SmartTab1.Click_Tab TAB_COMMITEEE_RES
               txtCommitPosition3.SetFocus
               OLD_lCLICKED_TAB = TAB_COMMITEEE_RES
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If
   
   'Validate Date
   If mskDate(1).Text <> gConstMskDate Then
        If Not Validate_Date(mskDate(1).Text, True, , "วันที่ (ผู้ขออนุมัติ)", , False) Then
               mLock.UnlockUI
               mskDate(1).Enabled = True
               mskDate(1).SetFocus
               GoTo BEFORE_EXIT
        End If
   End If
    
   If mskDate(2).Text <> gConstMskDate Then
        If Not Validate_Date(mskDate(2).Text, True, , "วันที่ (ผู้ควบคุมงบประมาณ)", , False) Then
               mLock.UnlockUI
               mskDate(2).Enabled = True
               mskDate(2).SetFocus
               GoTo BEFORE_EXIT
        End If
   End If
       
   If mskDate(4).Text <> gConstMskDate Then
        If Not Validate_Date(mskDate(4).Text, True, , "วันที่ (ผู้ตรวจสอบ)", , False) Then
               mLock.UnlockUI
               mskDate(4).Enabled = True
               mskDate(4).SetFocus
               GoTo BEFORE_EXIT
        End If
   End If
       
   If mskDate(3).Text <> gConstMskDate Then
        If Not Validate_Date(mskDate(3).Text, True, , "วันที่ (ผู้อนุมัติ)", , False) Then
               mLock.UnlockUI
               mskDate(3).Enabled = True
               mskDate(3).SetFocus
               GoTo BEFORE_EXIT
        End If
   End If
   
   Validate_DataMaster = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DataMaster")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataMaster", gErrhandler.LastErrMsg
End Function

Private Sub loadGOfficer()
   On Error GoTo ErrHandle
   Dim arr1() As String
   Dim arr2() As String
   Dim ctrl As control
   Dim i As Long
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   arr1 = gCboOfficer.gArrayText1
   arr2 = gCboOfficer.gArrayText2
   For i = 0 To gCboOfficer.ListCount - 1
      cboCommitName1.AddItemData arr1(i), arr2(i)
      cboCommitName1.LockLevel = cbsOffice
      cboCommitName2.AddItemData arr1(i), arr2(i)
      cboCommitName2.LockLevel = cbsOffice
      cboCommitName3.AddItemData arr1(i), arr2(i)
      cboCommitName3.LockLevel = cbsOffice
      cboCommitName4.AddItemData arr1(i), arr2(i)
      cboCommitName4.LockLevel = cbsOffice
      cboCommitName5.AddItemData arr1(i), arr2(i)
      cboCommitName5.LockLevel = cbsOffice
      cboCommitName6.AddItemData arr1(i), arr2(i)
      cboCommitName6.LockLevel = cbsOffice
      cboCommitName7.AddItemData arr1(i), arr2(i)
      cboCommitName7.LockLevel = cbsOffice
      cboCommitName8.AddItemData arr1(i), arr2(i)
      cboCommitName8.LockLevel = cbsOffice
      cboCommitName9.AddItemData arr1(i), arr2(i)
      cboCommitName9.LockLevel = cbsOffice
      cboProposeName.AddItemData arr1(i), arr2(i)
      cboProposeName.LockLevel = cbsOffice
      cboControlBudgetName.AddItemData arr1(i), arr2(i)
      cboControlBudgetName.LockLevel = cbsOffice
      cboApproveName.AddItemData arr1(i), arr2(i)
      cboApproveName.LockLevel = cbsOffice
      cboAuditName.AddItemData arr1(i), arr2(i)
      cboAuditName.LockLevel = cbsOffice
      cboReceiveCase1Name.AddItemData arr1(i), arr2(i)
      cboReceiveCase1Name.LockLevel = cbsOffice
      cboReceiveCase2Name.AddItemData arr1(i), arr2(i)
      cboReceiveCase2Name.LockLevel = cbsOffice
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadGOfficer")
   Err.Raise gErrhandler.LastErrNo, "loadGOfficer", gErrhandler.LastErrMsg
End Sub

Private Function validate_Date_LognName() As Boolean
   On Error GoTo ErrHandle
   validate_Date_LognName = False
   
   If mskDate(CONST_APPROVE_DATE).Text = gConstMskDate Then GoTo BEFORE_EXIT
   If mskDate(CONST_CTRL_BUDGET_DATE).Text = gConstMskDate Then GoTo BEFORE_EXIT
   If mskDate(CONST_AUDIT_DATE).Text = gConstMskDate Then GoTo BEFORE_EXIT
   If mskDate(CONST_PROPOSE_DATE).Text = gConstMskDate Then GoTo BEFORE_EXIT
   validate_Date_LognName = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validate_Date_LognName")
   Err.Raise gErrhandler.LastErrNo, "validate_Date_LognName", gErrhandler.LastErrMsg
End Function

Private Sub cboProcureMethod_Click()
On Error GoTo ErrHandle
   
  Call SetReqBgStep
   
   If cboProcureMethod.listindex = 3 Then
      mCurTab = 1
      'mMsgCommit = "คณะกรรมการพิจารณาฯ"
   Else
      mCurTab = 0
      'mMsgCommit = "คณะกรรมการเปิดซองฯ"
   End If
   mMsgCommit = "คณะกรรมการพิจารณาฯ"
   Call SetShowCurrentTab(mCurTab)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboProcureMethod_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDomain_Click()
   On Error GoTo ErrHandle
   Dim sCoh_no As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   '#############  Load Form Report Type ################
   Dim frmDomain As frmEMSS602c
   Set frmDomain = New frmEMSS602c
'   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
'        frmDomain.ScreenMode = True
'   Else
        frmDomain.ScreenMode = False
'   End If
   frmDomain.Show vbModal
   
   If Not frmDomain.P_SAVE Then
      GoTo BEFORE_EXIT
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI

   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDomain_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRemark_Click(Index As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then Exit Sub
  
   If cboProcureMethod.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, Label1.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   Dim frm As frmEMSS647s
   Set frm = New frmEMSS647s
   If mCArrayProcureMethod.ItemCount > 0 And cboProcureMethod.listindex > -1 Then
      frm.gProcuteMethod = mCArrayProcureMethod(cboProcureMethod.listindex + 1, COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD)
      frm.gProcuteMethodName = mCArrayProcureMethod(cboProcureMethod.listindex + 1, COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC)
   End If

   Load frm
   frm.Show vbModal
   If frm.Choose Then
      Select Case Index
        Case 0: txtREMARK1.Text = frm.gRemark
        Case 1: txtREMARK2.Text = frm.gRemark
        Case 2: txtREMARK3.Text = frm.gRemark
        Case 3: txtREMARK4.Text = frm.gRemark
        Case 4: txtREMARK5.Text = frm.gRemark
      End Select
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRemark_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Combo2_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If bFormLoad Then GoTo BEFORE_EXIT

   If Index = 0 Then
      If Combo2(Index).listindex = 1 Then
         
         cboCommitName2.Locked = True
         cboCommitName3.Locked = True
         txtCommitPosition2.Locked = True
         txtCommitPosition3.Locked = True
         
         cboCommitName2.TextStamp ""
         cboCommitName3.TextStamp ""
         
         txtCommitPosition2.Text = ""
         txtCommitPosition3.Text = ""
         
         Combo2(1).Locked = True
         Combo2(1).Enabled = False
         Combo2(2).Locked = True
         Combo2(2).Enabled = False
      Else
         
         txtCommitPosition2.Locked = False
         txtCommitPosition3.Locked = False
         cboCommitName2.Locked = False
         cboCommitName3.Locked = False
         txtCommitPosition2.Locked = False
         txtCommitPosition3.Locked = False
         
         txtCommitPosition2.Enabled = True
         txtCommitPosition3.Enabled = True
         cboCommitName2.Enabled = True
         cboCommitName3.Enabled = True
         
         Combo2(1).Locked = False
         Combo2(1).Enabled = True
         Combo2(2).Locked = False
         Combo2(2).Enabled = True
      End If
    
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Combo2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command1_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index = 0 Then
      GrdEX2.Enabled = True
      If Not Validate_DataDetail(1) Then GoTo BEFORE_EXIT
      Call DeleteData_Ex2
      GoTo BEFORE_EXIT
   ElseIf Index = 1 Then
      GrdEX2.Enabled = True
      If Not Validate_DataDetail(0) Then GoTo BEFORE_EXIT
      If EditData_Ex2(0) Then
      
      Else
         mLock.UnlockUI
         SmartTextBox1.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Index = 2 Then
      If Not Validate_DataDetail(1) Then GoTo BEFORE_EXIT
      GrdEX2.Enabled = False
      mLock.UnlockUI
      If Not GrdEX2.Enabled Then
         GrdEX2.Enabled = True
         If GrdEX2.ItemCount > 0 Then
            GrdEX2.row = GrdEX2.ItemCount
         End If
      End If
      Call ClearField(4)
      'Command1(0).Visible = False
      Command1(1).Visible = False
      'Command1(2).Visible = False
      Command1(3).Visible = True
      Command1(3).Enabled = True
      Command1(4).Visible = True
      Command1(4).Enabled = True
      SmartTextBox3.SetFocus
      GrdEX2.Enabled = False
      GoTo BEFORE_EXIT
   ElseIf Index = 3 Then
      GrdEX2.Enabled = True
      If Not Validate_DataDetail(0) Then GoTo BEFORE_EXIT
      If EditData_Ex2(1) Then
         SmartTextBox1.Text = ""
         SmartTextBox2.Text = ""
         SmartTextBox3.Text = ""
         SmartTextBox4.Text = ""
         SmartTextBox5.Text = ""
         mLock.UnlockUI
         SmartTextBox3.SetFocus
      Else
         mLock.UnlockUI
         SmartTextBox1.SetFocus
      End If
      GrdEX2.Enabled = False
      GoTo BEFORE_EXIT
   ElseIf Index = 4 Then
      GrdEX2.Enabled = True
      'Command1(0).Visible = True
      Command1(1).Visible = True
      'Command1(2).Visible = True
      Command1(3).Visible = False
      Command1(4).Visible = False
      Call PutData
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DeleteData_Ex2()
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim GridRow As Long
   mTot_quotation_price_ex2 = ""
   '************** Mode Delete **********
   If GrdEX2.row > 0 Then
      If mCArray2.ItemCount > 0 Then
         iRow = GrdEX2.row
         '         If mCArray2.data(GrdEX2.RowIndex(GrdEX2.Row), CONST_EX2_FLAG_FOR_DEL) = gFlagForDelete.Delete Then
         If GrdEX2.ItemCount = 1 Then
            Call GetResMsg(0, GetMsg(Delete_Data_Fail, "ต้องมีรายการข้อมูล อย่างน้อย 1 รายการ "), , vbExclamation, MSG_TITLE_INFORMATION)
         Else
            If MsgBox(GetMsg(Delete_Data_Confirm, "รายการจัดจ้างนี้"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
            mCArray2.Remove GrdEX2.RowIndex(GrdEX2.row)
            Call OrderSeqEx2
            mCGridEx2.Rebind
            If GrdEX2.ItemCount <> 0 Then
               GrdEX2.row = iRow
               For GridRow = 1 To mCArray2.ItemCount
                  mTot_quotation_price_ex2 = Format_Number(val(Format_Number(Trim$(mTot_quotation_price_ex2), 2, False)) + val(Format_Number(Trim$(mCArray2.data(GrdEX2.RowIndex(GridRow), CONST_EX2_TOT_PRICE)), 2, False)), 2, True)
               Next
            
            Else
               Call ClearField(4)
            End If
            PutData
         End If
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData_Ex2")
   Err.Raise gErrhandler.LastErrNo, "DeleteData_Ex2", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE

   Call Refresh_Tab_Control(Me)
    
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
   bFormLoad = True
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdView(0).tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdPrint2.tag = "PRINT2"
   cmdReqReserved.tag = "REQ_RESERVE"
   cmdCancelReqReserved.tag = "CANCEL_REQ_RESERVE"
   cmdDomain.Visible = False

   Set mcArrayF104_Left = New CgrdArray
   Set mcArrayF104_Right = New CgrdArray
   Set mcArrayF020_Left = New CgrdArray
   Set mcArrayF020_Right = New CgrdArray
   
   Set mCArray3 = New CgrdArray
   Call mCArray3.init(CONST_EX1_COL_COUNT)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CgrdArray
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(4).Picture = LoadResPicture("CALENDAR", 0)
   
   mScreenMasterMode.Mode = Initial
   Call InitForm_Style(Me, True, True, True)
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call AddItem
   Call LoadCboProcureMethod(cboProcureMethod, mCArrayProcureMethod, "C", , False)
   cboDay.listindex = 0
   cboProcureMethod.listindex = 0
   cboProcureType.listindex = 0
   Combo2(0).listindex = 0
   Combo2(1).listindex = 0
   Combo2(2).listindex = 0
   Combo2(0).Enabled = False
   Combo2(1).Enabled = False
   Combo2(2).Enabled = False
   cboVAT.listindex = 0
   cboVAT.Enabled = False
   cboModule.listindex = 0
   cboModule.Enabled = False
   Call InitTab
   mskDate(0).Text = gConstMskDate
   lblReqStatus.Caption = ""
   Call InitGridEx1
   Call InitGridEx2
   mF104_CHOOSE = False
   mF020_CHOOSE = False
   mOld_Doc_no = ""
   loadGOfficer
   bFormLoad = False
   mCboProcureTypeFlag = False
   
   chkRegBgStep.Visible = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskDoh_id.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      MskDoh_id.Mask = gConstMachineMask8
   End If
   
   ReArrangeFrame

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

Private Sub SetTerminateAllTab()
   Call SmartTab1(0).UsrTabTerminate_EX
   Call SmartTab1(1).UsrTabTerminate_EX
End Sub

Private Sub Form_Unload(CANCEL As Integer)
   On Error GoTo ErrHandle
   
   Call SetTerminateAllTab
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mCArray2 = Nothing
   Set mCGridEx2 = Nothing
   Set mCArray3 = Nothing
   Set mcArrayF104_Left = Nothing
   Set mcArrayF104_Right = Nothing
   Set mcArrayF020_Left = Nothing
   Set mcArrayF020_Right = Nothing
   Set frmEMSS630 = Nothing
   Set frmEMSS622 = Nothing
   Set frmEMSS621 = Nothing
   Set frmEMSS602 = Nothing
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

Private Sub GrdEX1_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call PutData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GrdEX1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GrdEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call PutData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GrdEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GrdEX2_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call PutData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GrdEX2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GrdEX2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call PutData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GrdEX2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Option1_Click(Index As Integer)
   On Error GoTo ErrHandle
   cmd1(0).Enabled = True
   cmd1(1).Enabled = True
   
   If Option1(0).value = True Then
      cmd1(0).Visible = True
      cmd1(1).Visible = False
      Frame2.Visible = False
      Frame6.Visible = True
   ElseIf Option1(2).value = True Then
      cmd1(0).Visible = True
      cmd1(1).Visible = False
      Frame2.Visible = False
      Frame6.Visible = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Option1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton_UI(p_iActMode As Enum_ScrMode)
   On Error GoTo ErrHandle
   Dim obj As control
   Dim i As Integer
   
   Call SetReqBgStep
   
   Select Case p_iActMode
        
      Case Initial
         For Each obj In Me
               
            If (TypeOf obj Is SmartTextBox) Or (TypeOf obj Is ComboBox) Then
               obj.Locked = True
            End If
               
            If (TypeOf obj Is OptionButton) Then
               obj.BackColor = COLOR_TAB_PANEL
            End If
            If TypeOf obj Is ComboBox Then
               obj.Enabled = False
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = False
            End If
         Next
            
         cmdReqReserved.Visible = False
         cmdCancelReqReserved.Visible = False
            
         Frame7(0).Enabled = False
         Frame6.Visible = True
         Frame2.Visible = False
         cmd1(0).Visible = False
         cmd1(1).Visible = False
         'cmd2.Enabled = True
         txtf101_no.Locked = False
         cmdView(0).Enabled = cBoolTag(cmdView(0).tag)
         cmd1(0).Visible = False
         cmd1(1).Visible = False
         Option1(0).Visible = False
         Option1(2).Visible = False
         cmdDate(0).Enabled = False
         cmdDate(1).Enabled = False
         cmdDate(2).Enabled = False
         cmdDate(3).Enabled = False
         cmdDate(4).Enabled = False
         cmd2.Enabled = False
         'Command1(0).Visible = True
         Command1(1).Visible = True
         'Command1(2).Visible = True
         Command1(3).Visible = False
         Command1(4).Visible = False
         Combo2(0).Enabled = False
         Combo2(1).Enabled = False
         Combo2(2).Enabled = False
         
         cboVAT.Locked = True
         cboVAT.Enabled = False
         cboModule.Locked = True
         cboModule.Enabled = False
         txtVAT.Enabled = False
         
         chkRegBgStep.Enabled = False
         For i = 0 To cmdRemark.count - 1
            cmdRemark(i).Enabled = False
         Next i
         
         cmdDomain.Enabled = False
         
      Case Add
         For Each obj In Me
            If (TypeOf obj Is SmartTextBox) Then
               obj.Locked = False
            End If
            If (TypeOf obj Is ComboBox) Then
               If obj.Name = cboProcureType.Name Or obj.Name = cboProcureMethod.Name Or _
                  obj.Name = cboDay.Name Or obj.Name = Combo2(0).Name Then
                  obj.Locked = False
                  obj.Enabled = True
               Else
                  obj.Locked = True
                  obj.Enabled = False
               End If
            End If
               
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
               
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = True
            End If
         Next
            
         cmdReqReserved.Visible = False
         cmdCancelReqReserved.Visible = False
            
         Call ForeverLocked
         Frame7(0).Enabled = True
         If (cboProcureType.listindex = 0) Or (cboProcureType.listindex = 1) Or (cboProcureType.listindex = 2) Then
            Option1(0).Visible = True
            Option1(0).Enabled = True
            Option1(0).value = True
            Option1(2).Visible = True
            Option1(2).Enabled = True
            Option1(2).value = False
            Frame2.Visible = False
            Frame6.Visible = True
            cmd1(0).Visible = True
            cmd1(1).Visible = False
            cmd2.Enabled = True
            'Command1(0).Visible = True
            'Command1(0).Enabled = True
            Command1(1).Visible = True
            Command1(1).Enabled = True
            'Command1(2).Visible = True
            'Command1(2).Enabled = True
            Command1(3).Visible = False
            Command1(4).Visible = False
            cmdDate(0).Enabled = True
            cmdDate(1).Enabled = True
            cmdDate(2).Enabled = True
            cmdDate(3).Enabled = True
            cmdDate(4).Enabled = True
         ElseIf (cboProcureType.listindex = 3) Then
            Option1(0).Visible = False
            Option1(0).value = False
            Option1(2).Visible = False
            Option1(2).value = False
            Frame2.Visible = True
            Frame6.Visible = False
            cmd1(0).Visible = False
            cmd1(1).Visible = True
            
            If mCArray2.ItemCount > 0 Then
               SmartTextBox1.Locked = False
               SmartTextBox2.Locked = False
               SmartTextBox3.Locked = False
               SmartTextBox4.Locked = False
               
               'Command1(0).Visible = True
               'Command1(0).Enabled = True
               Command1(1).Visible = True
               Command1(1).Enabled = True
               'Command1(2).Visible = True
               'Command1(2).Enabled = True
               Command1(3).Visible = False
               Command1(4).Visible = False
            Else
               SmartTextBox1.Locked = True
               SmartTextBox2.Locked = True
               SmartTextBox3.Locked = True
               SmartTextBox4.Locked = True
               
               'Command1(0).Visible = True
               'Command1(0).Enabled = False
               Command1(1).Visible = True
               Command1(1).Enabled = False
               'Command1(2).Visible = True
               'Command1(2).Enabled = True
               Command1(3).Visible = False
               Command1(4).Visible = False
            End If
            
            cmdDate(0).Enabled = True
            cmdDate(1).Enabled = True
            cmdDate(2).Enabled = True
            cmdDate(3).Enabled = True
            cmdDate(4).Enabled = True
         End If
         cmdView(0).Enabled = False
         txtQuotation.Locked = False
         If Not mCboProcureTypeFlag Then
            ClearField (0)
         End If
         '28/03/2548
         cboVAT.Locked = False
         cboVAT.Enabled = True
         cboVAT.listindex = 0
         
         cboModule.Locked = False
         cboModule.Enabled = True
         cboModule.listindex = 0
         txtVAT.Enabled = True
         Call Get_Vat
         
         chkRegBgStep.Enabled = True
         For i = 0 To cmdRemark.count - 1
            cmdRemark(i).Enabled = True
         Next i
         
         cmdDomain.Enabled = True
         
      Case edit
         
         cmdReqReserved.Visible = False
         cmdCancelReqReserved.Visible = False
            
         Select Case mReqStatus
            Case REQ_STATUS_REQUEST

               For Each obj In Me
                  If (TypeOf obj Is SmartTextBox) Then
                     obj.Locked = False
                  End If
                  If (TypeOf obj Is ComboBox) Then
                     If obj.Name = cboProcureType.Name Then
                        obj.Locked = True
                        obj.Enabled = False
                     Else
                        If mCheckPro_Status = True And obj.Name = cboProcureMethod.Name Then
                           obj.Locked = True
                           obj.Enabled = False
                        Else
                           obj.Locked = False
                           obj.Enabled = True
                        End If
                     End If
                     obj.Locked = False
                  End If
                  If TypeOf obj Is ComboSelect Then
                     obj.Locked = False
                  End If
               Next
               
               Call ForeverLocked '--Create, Update [User, Date]
               Frame7(0).Enabled = False
               cmd1(0).Visible = False
               cmd1(1).Visible = False
               cmd2.Enabled = True
               mskDate(0).Enabled = True
                  
               mskDate(1).Enabled = True
               mskDate(2).Enabled = True
               mskDate(3).Enabled = True
               mskDate(4).Enabled = True
               cmdDate(1).Enabled = True
               cmdDate(2).Enabled = True
               cmdDate(3).Enabled = True
               cmdDate(4).Enabled = True
                  
               cmdDate(0).Enabled = True
               'Command1(0).Visible = True
               'Command1(0).Enabled = True
               Command1(1).Visible = True
               Command1(1).Enabled = True
               'Command1(2).Visible = True
               'Command1(2).Enabled = True
               Command1(3).Visible = False
               Command1(4).Visible = False
                  
               If mDOC_STATUS = "Y" Then
                  cmd2.Enabled = False
                  txtQuotation.Locked = True
                  'Command1(0).Enabled = False
                  Command1(1).Enabled = False
                  'Command1(2).Enabled = False
                  Command1(3).Enabled = False
                  Command1(4).Enabled = False
                  SmartTextBox1.Locked = True
                  SmartTextBox2.Locked = True
                  SmartTextBox3.Locked = True
                  SmartTextBox4.Locked = True
               End If
                  
               cmdView(0).Enabled = False
               
               cboVAT.Locked = False
               cboVAT.Enabled = True
                  
               If cboVAT.listindex = 2 Then
                  txtVAT.Enabled = False
               Else
                  txtVAT.Enabled = True
               End If
               
               cboModule.Locked = False
               cboModule.Enabled = True
               
               chkRegBgStep.Enabled = True
               For i = 0 To cmdRemark.count - 1
                  cmdRemark(i).Enabled = True
               Next i
               
               cmdDomain.Enabled = True

            Case REQ_STATUS_REQUEST_RESERVE, REQ_STATUS_RESERVED
               
               txtf101_no.Locked = True
               cmdView(0).Enabled = False
               mskDate(0).Enabled = False
               cmdDate(0).Enabled = False
               txtInform.Locked = True
               txtSubject.Locked = True
               cboVAT.Locked = True: cboVAT.Enabled = False
               txtVAT.Locked = True
               If cboModule.listindex >= 0 Then
                  cboModule.Locked = True: cboModule.Enabled = False
               Else
                  'support old data MODULE_PRICE is not null จึงต้องเปิดให้แก้ไข (ถ้ายังไม่มีข้อมูล)
                  cboModule.Locked = False: cboModule.Enabled = True
               End If
               
               txtReason.Locked = True
               
               'Detail
               txtQuotation.Locked = True
               cmd2.Enabled = False
               
               'TAB1
               cboProcureType.Locked = True: cboProcureType.Enabled = False
               Option1(0).Enabled = False
               Option1(2).Enabled = False
               cboProcureMethod.Locked = True: cboProcureMethod.Enabled = False
               txtProcureReason.Enabled = False
               txtExpectPrice.Enabled = False
               txtFinishDate.Enabled = False
               cboDay.Locked = True: cboDay.Enabled = False
                  
               'TAB2
               cboProposeName.Locked = False: cboProposeName.Enabled = True
               txtProposePos.Locked = False
               mskDate(1).Enabled = True
               cmdDate(1).Enabled = True
                  
               cboControlBudgetName.Locked = False: cboControlBudgetName.Enabled = True
               txtControlBudgetPos.Locked = False
               mskDate(2).Enabled = True
               cmdDate(2).Enabled = True

               cboAuditName.Locked = False: cboAuditName.Enabled = True
               txtAuditPos.Locked = False
               mskDate(4).Enabled = True
               cmdDate(4).Enabled = True
                  
               cboApproveName.Locked = False: cboApproveName.Enabled = True
               txtApprovePos.Locked = False
               mskDate(3).Enabled = True
               cmdDate(3).Enabled = True
                  
               'TAB3
               cboReceiveCase1Name.Locked = False: cboReceiveCase1Name.Enabled = True
               txtReceiveCase1Pos.Locked = False
                  
               cboReceiveCase2Name.Locked = False: cboReceiveCase2Name.Enabled = True
               txtReceiveCase2Pos.Locked = False
                  
               'TAB4 Remark
               txtREMARK1.Locked = False
               txtREMARK2.Locked = False
               txtREMARK3.Locked = False
               txtREMARK4.Locked = False
               txtREMARK5.Locked = False
               For i = 0 To cmdRemark.count - 1
                  cmdRemark(i).Enabled = True
               Next i
               
               cmdDomain.Enabled = True
                  
               'TAB5
               cboCommitName4.Locked = False:   cboCommitName4.Enabled = True
               txtCommitPosition4.Locked = False
                  
               cboCommitName5.Locked = False: cboCommitName5.Enabled = True
               txtCommitPosition5.Locked = False
                  
               cboCommitName6.Locked = False: cboCommitName6.Enabled = True
               txtCommitPosition6.Locked = False

               'TAB6
               cboCommitName1.Locked = False: cboCommitName1.Enabled = True
               txtCommitPosition1.Locked = False
               Combo2(0).Locked = False: Combo2(0).Enabled = True
                  
               cboCommitName2.Locked = False: cboCommitName2.Enabled = True
               txtCommitPosition2.Locked = False
               Combo2(1).Locked = False: Combo2(1).Enabled = True
                  
               cboCommitName3.Locked = False: cboCommitName3.Enabled = True
               txtCommitPosition3.Locked = False
               Combo2(2).Locked = False: Combo2(2).Enabled = True
                  
               'TAB7
               cboCommitName7.Locked = False: cboCommitName7.Enabled = True
               txtCommitPosition7.Locked = False
                  
               cboCommitName8.Locked = False: cboCommitName8.Enabled = True
               txtCommitPosition8.Locked = False
                  
               cboCommitName9.Locked = False: cboCommitName9.Enabled = True
               txtCommitPosition9.Locked = False
               
               chkRegBgStep.Enabled = False
                  
         End Select
            
      Case Ready
            
         Select Case mReqStatus
            Case REQ_STATUS_REQUEST 'New Document
               cmdEdit.Enabled = True
               cmdDelete.Enabled = True
            Case REQ_STATUS_REQUEST_RESERVE, REQ_STATUS_RESERVED '"Request Reserve Money" or "Reserved Money" Document
               cmdEdit.Enabled = True
               cmdDelete.Enabled = False
               If txtProcureReason.Locked Then txtProcureReason.Enabled = True
               If txtExpectPrice.Locked Then txtExpectPrice.Enabled = True
               If txtFinishDate.Locked Then txtFinishDate.Enabled = True
            Case Else
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
         End Select
            
         '/--------- 20 / 01 / 2555 --------/
            
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name <> txtf101_no.Name Then
                  obj.Locked = True
               Else
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is ComboBox Then
               obj.Enabled = False
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = False
            End If
         Next obj
         Option1(0).Visible = True
         Option1(2).Visible = True
         cmdPrint2.Top = 6720
         cmdPrint2.Left = 7590
         Frame7(0).Enabled = False
         cmd1(0).Visible = False
         cmd1(1).Visible = False
         cmd2.Enabled = False
         txtf101_no.Locked = False
         cmdView(0).Enabled = cBoolTag(cmdView(0).tag)
         'Command1(0).Visible = True
         'Command1(0).Enabled = False
         Command1(1).Visible = True
         Command1(1).Enabled = False
         'Command1(2).Visible = True
         'Command1(2).Enabled = False
         Command1(3).Visible = False
         Command1(4).Visible = False
            
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         mskDate(1).Enabled = False
         mskDate(2).Enabled = False
         mskDate(3).Enabled = False
         mskDate(4).Enabled = False
         cmdDate(1).Enabled = False
         cmdDate(2).Enabled = False
         cmdDate(3).Enabled = False
         cmdDate(4).Enabled = False
            
         If mDOC_STATUS = "Y" Then
            cmd2.Enabled = False
            txtQuotation.Locked = True
            'Command1(0).Enabled = False
            Command1(1).Enabled = False
            'Command1(2).Enabled = False
            Command1(3).Enabled = False
            Command1(4).Enabled = False
            SmartTextBox1.Locked = True
            SmartTextBox2.Locked = True
            SmartTextBox3.Locked = True
            SmartTextBox4.Locked = True
         End If
         
         cboVAT.Locked = True
         cboVAT.Enabled = False
         txtVAT.Enabled = False
         
         cboModule.Locked = True
         cboModule.Enabled = False
         
         chkRegBgStep.Enabled = False
         For i = 0 To cmdRemark.count - 1
            cmdRemark(i).Enabled = False
         Next i
         
         cmdDomain.Enabled = True

         Call ChkAccStatus
   End Select
    
    'Disable Alway
    MskDoh_id.Enabled = False
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_UI")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetReqBgStep()
On Error GoTo ErrHandle

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
        With gProcureMethod
           Select Case EncodeProcureMethod(cboProcureMethod.listindex)
              Case .Choose, .Quotation, .Tender, .Ebidding, .AnnQuotation
                 chkRegBgStep.Visible = True
              Case Else
                 chkRegBgStep.Visible = False
           End Select
        End With
Else
    chkRegBgStep.value = vbUnchecked
    chkRegBgStep.Visible = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetReqBgStep")
   Err.Raise gErrhandler.LastErrNo, "SetReqBgStep", gErrhandler.LastErrMsg
End Sub

Private Function GetReqBgStep() As Boolean
On Error GoTo ErrHandle
Dim pValue As Boolean

With gProcureMethod
   Select Case EncodeProcureMethod(cboProcureMethod.listindex)
      Case .Choose, .Quotation, .Tender, .Ebidding, .AnnQuotation
         If chkRegBgStep.value <> 0 Then
            pValue = True
         Else
            pValue = False
         End If
      Case Else
         pValue = False
   End Select
End With

   GetReqBgStep = pValue

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetReqBgStep")
   Err.Raise gErrhandler.LastErrNo, "GetReqBgStep", gErrhandler.LastErrMsg
End Function


Private Sub SmartTab1_Click(idx As Integer, Index As Integer)
   On Error GoTo ErrHandle
  
   If Index = TAB_MAIN Then
      lCLICKED_TAB = TAB_MAIN
      Frame3.Visible = False
      Frame4.Visible = True
      Frame8.Visible = False
      Frame10.Visible = False
      Frame11.Visible = False
      fraLongName.Visible = False
      FrameREMARK.Visible = False
   ElseIf Index = TAB_LONGNAME Then 'ผู้ลงนาม
      lCLICKED_TAB = TAB_LONGNAME
      Frame3.Visible = False
      Frame4.Visible = False
      Frame8.Visible = False
      Frame10.Visible = False
      Frame11.Visible = False
      fraLongName.Visible = True
      FrameREMARK.Visible = False
   ElseIf Index = TAB_REMARK Then 'REMARK
      lCLICKED_TAB = TAB_REMARK
      Frame3.Visible = False
      Frame4.Visible = False
      Frame8.Visible = False
      Frame10.Visible = False
      Frame11.Visible = False
      fraLongName.Visible = False
      FrameREMARK.Visible = True
   ElseIf Index = TAB_COMMITEEE_RES Then
      lCLICKED_TAB = TAB_COMMITEEE_RES
      Frame3.Visible = True
      Frame4.Visible = False
      Frame8.Visible = False
      Frame10.Visible = False
      Frame11.Visible = False
      fraLongName.Visible = False
      FrameREMARK.Visible = False
   ElseIf Index = TAB_COMMITEEE_G1 Then
      lCLICKED_TAB = TAB_COMMITEEE_G1
      Frame3.Visible = False
      Frame4.Visible = False
      Frame8.Visible = True
      Frame10.Visible = False
      Frame11.Visible = False
      fraLongName.Visible = False
      FrameREMARK.Visible = False
   ElseIf Index = TAB_JN Then
      lCLICKED_TAB = TAB_JN
      Frame3.Visible = False
      Frame4.Visible = False
      Frame8.Visible = False
      Frame10.Visible = False
      Frame11.Visible = True
      fraLongName.Visible = False
      FrameREMARK.Visible = False
   ElseIf Index = TAB_COMMITEEE_G2 Then
      lCLICKED_TAB = TAB_COMMITEEE_G2
      Frame3.Visible = False
      Frame4.Visible = False
      Frame8.Visible = False
      Frame10.Visible = True
      Frame11.Visible = False
      fraLongName.Visible = False
      FrameREMARK.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTextBox2_LostFocus()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim tmp_price As String

   If Trim$(SmartTextBox2.Text) = "" Then GoTo BEFORE_EXIT
   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      If Trim$(SmartTextBox2.Text) <> "" Then
         tmp_price = Format_Number(Trim$(SmartTextBox2.Text), 0, True)
         If Len(tmp_price) > 7 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวน", " [ตัวเลข 6 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            SmartTextBox2.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Not IsNumeric(SmartTextBox2.Text) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวน", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            SmartTextBox2.SetFocus
            GoTo BEFORE_EXIT
         End If
         SmartTextBox2.Text = Format_Number(Trim$(SmartTextBox2.Text), 0, True)
      Else
         SmartTextBox2.Text = ""
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SmartTextBox2_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTextBox4_Change()
   On Error GoTo ErrHandle

   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      SmartTextBox5.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTextBox4_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTextBox4_LostFocus()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmp_price As String

   If Trim$(SmartTextBox4.Text) = "" Then GoTo BEFORE_EXIT
   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      If Trim$(SmartTextBox4.Text) <> "" Then
         tmp_price = Format_Number(Trim$(SmartTextBox4.Text), 2, True)
         If Len(tmp_price) > 12 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่สืบทราบ หน่วยละ", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            SmartTextBox4.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Not IsNumeric(SmartTextBox4.Text) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่สืบทราบ หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            SmartTextBox4.SetFocus
            GoTo BEFORE_EXIT
         End If
         SmartTextBox4.Text = Format_Number(Trim$(SmartTextBox4.Text), 2, True)
         SmartTextBox5.Text = Format_Number((val(Format_Number(Trim$(SmartTextBox4.Text), 2, False)) * val(Trim$(SmartTextBox2.Text))), 2, True)
      Else
         SmartTextBox4.Text = ""
         SmartTextBox5.Text = ""
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SmartTextBox4_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApproveName_Change()
   On Error GoTo ErrHandle
   txtApprovePos.Text = cboApproveName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboApproveName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboApproveName_Click()
   On Error GoTo ErrHandle
   txtApprovePos.Text = cboApproveName.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboApproveName.Text = "" Then GoTo BEFORE_EXIT
   If cboApproveName.Text = cboProposeName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboApproveName.Enabled Then cboApproveName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboApproveName.Text = cboControlBudgetName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboApproveName.Enabled Then cboApproveName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboApproveName.Text = cboAuditName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboApproveName.Enabled Then cboApproveName.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboApproveName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboAuditName_Change()
   On Error GoTo ErrHandle
   txtAuditPos.Text = cboAuditName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboAuditName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboAuditName_Click()
   On Error GoTo ErrHandle
   txtAuditPos.Text = cboAuditName.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboAuditName.Text = "" Then GoTo BEFORE_EXIT
   If cboAuditName.Text = cboProposeName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboAuditName.Enabled Then cboAuditName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboAuditName.Text = cboControlBudgetName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboAuditName.Enabled Then cboAuditName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboAuditName.Text = cboApproveName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboAuditName.Enabled Then cboAuditName.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboAuditName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName1_Change()
   On Error GoTo ErrHandle
   txtCommitPosition1.Text = cboCommitName1.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName1_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName1_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName1_Click()
   On Error GoTo ErrHandle
   txtCommitPosition1.Text = cboCommitName1.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboCommitName1.Text = "" Then GoTo BEFORE_EXIT
   If cboCommitName1.Text = cboCommitName2.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการตรวจรับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName1.Enabled Then cboCommitName1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboCommitName1.Text = cboCommitName3.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการตรวจรับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName1.Enabled Then cboCommitName1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName1_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName1_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName2_Change()
   On Error GoTo ErrHandle
   txtCommitPosition2.Text = cboCommitName2.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName2_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName2_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName2_Click()
   On Error GoTo ErrHandle
   txtCommitPosition2.Text = cboCommitName2.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT

   If cboCommitName2.Text = "" Then GoTo BEFORE_EXIT
   If cboCommitName2.Text = cboCommitName1.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการตรวจรับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName2.Enabled Then cboCommitName2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboCommitName2.Text = cboCommitName3.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการตรวจรับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName2.Enabled Then cboCommitName2.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName2_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName2_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName3_Change()
   On Error GoTo ErrHandle
   txtCommitPosition3.Text = cboCommitName3.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName3_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName3_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName3_Click()
   On Error GoTo ErrHandle
   txtCommitPosition3.Text = cboCommitName3.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT

   If cboCommitName3.Text = "" Then GoTo BEFORE_EXIT
   If cboCommitName3.Text = cboCommitName1.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการตรวจรับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName3.Enabled Then cboCommitName3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboCommitName3.Text = cboCommitName2.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการตรวจรับ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName3.Enabled Then cboCommitName3.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName3_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName3_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName4_Change()
   On Error GoTo ErrHandle
   txtCommitPosition4.Text = cboCommitName4.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName4_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName4_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName4_Click()
   On Error GoTo ErrHandle
   txtCommitPosition4.Text = cboCommitName4.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboCommitName4.Text = "" Then GoTo BEFORE_EXIT
   
   If cboCommitName4.Text = cboCommitName5.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการประเมินฯ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName4.Enabled Then cboCommitName4.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboCommitName4.Text = cboCommitName6.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการประเมินฯ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName4.Enabled Then cboCommitName4.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName4_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName4_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName5_Change()
   On Error GoTo ErrHandle
   txtCommitPosition5.Text = cboCommitName5.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName5_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName5_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName5_Click()
   On Error GoTo ErrHandle
   txtCommitPosition5.Text = cboCommitName5.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboCommitName5.Text = "" Then GoTo BEFORE_EXIT
   
   If cboCommitName5.Text = cboCommitName4.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการประเมินฯ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName5.Enabled Then cboCommitName5.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboCommitName5.Text = cboCommitName6.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการประเมินฯ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName5.Enabled Then cboCommitName5.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName5_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName5_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName6_Change()
   On Error GoTo ErrHandle
   txtCommitPosition6.Text = cboCommitName6.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName6_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName6_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName6_Click()
   On Error GoTo ErrHandle
   txtCommitPosition6.Text = cboCommitName6.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboCommitName6.Text = "" Then GoTo BEFORE_EXIT
   
   If cboCommitName6.Text = cboCommitName4.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการประเมินฯ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName6.Enabled Then cboCommitName6.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboCommitName6.Text = cboCommitName5.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการประเมินฯ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName6.Enabled Then cboCommitName6.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName6_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName6_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName7_Change()
   On Error GoTo ErrHandle
   txtCommitPosition7.Text = cboCommitName7.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName7_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName7_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName7_Click()
   On Error GoTo ErrHandle
   txtCommitPosition7.Text = cboCommitName7.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboCommitName7.Text = "" Then GoTo BEFORE_EXIT
   
   If cboCommitName7.Text = cboCommitName8.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อ" & mMsgCommit), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName7.Enabled Then cboCommitName7.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboCommitName7.Text = cboCommitName9.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อ" & mMsgCommit), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName7.Enabled Then cboCommitName7.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName7_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName7_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName8_Change()
   On Error GoTo ErrHandle
   txtCommitPosition8.Text = cboCommitName8.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName8_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName8_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName8_Click()
   On Error GoTo ErrHandle
   txtCommitPosition8.Text = cboCommitName8.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboCommitName8.Text = "" Then GoTo BEFORE_EXIT
   
   If cboCommitName8.Text = cboCommitName7.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อ" & mMsgCommit), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName8.Enabled Then cboCommitName8.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboCommitName8.Text = cboCommitName9.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อ" & mMsgCommit), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName8.Enabled Then cboCommitName8.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName8_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName8_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName9_Change()
   On Error GoTo ErrHandle
   txtCommitPosition9.Text = cboCommitName9.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName9_Change")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName9_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboCommitName9_Click()
   On Error GoTo ErrHandle
   txtCommitPosition9.Text = cboCommitName9.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboCommitName9.Text = "" Then GoTo BEFORE_EXIT
   
   If cboCommitName9.Text = cboCommitName7.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อ" & mMsgCommit), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName9.Enabled Then cboCommitName9.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboCommitName9.Text = cboCommitName8.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อ" & mMsgCommit), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCommitName9.Enabled Then cboCommitName9.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommitName9_Click")
   Err.Raise gErrhandler.LastErrNo, "cboCommitName9_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboControlBudgetName_Change()
   On Error GoTo ErrHandle
   txtControlBudgetPos.Text = cboControlBudgetName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboControlBudgetName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboControlBudgetName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboControlBudgetName_Click()
   On Error GoTo ErrHandle
   txtControlBudgetPos.Text = cboControlBudgetName.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboControlBudgetName.Text = "" Then GoTo BEFORE_EXIT
   
   If cboControlBudgetName.Text = cboProposeName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboControlBudgetName.Enabled Then cboControlBudgetName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboControlBudgetName.Text = cboApproveName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboControlBudgetName.Enabled Then cboControlBudgetName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboControlBudgetName.Text = cboAuditName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboControlBudgetName.Enabled Then cboControlBudgetName.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboControlBudgetName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboControlBudgetName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboProcureType_Click()
   On Error GoTo ErrHandle

   If mScreenMasterMode.Mode = Add Then
      mCboProcureTypeFlag = True
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      mCboProcureTypeFlag = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cbobuy_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboProposeName_Change()
   On Error GoTo ErrHandle
   txtProposePos.Text = cboProposeName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboProposeName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboProposeName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboProposeName_Click()
   On Error GoTo ErrHandle
   txtProposePos.Text = cboProposeName.Text2
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboProposeName.Text = "" Then GoTo BEFORE_EXIT
   If cboProposeName.Text = cboControlBudgetName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboProposeName.Enabled Then cboProposeName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboProposeName.Text = cboApproveName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboProposeName.Enabled Then cboProposeName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboProposeName.Text = cboAuditName.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboProposeName.Enabled Then cboProposeName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboProposeName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboProposeName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboReceiveCase1Name_Change()
   txtReceiveCase1Pos.Text = cboReceiveCase1Name.Text2
End Sub

Private Sub cboReceiveCase1Name_Click()
   On Error GoTo ErrHandle
   txtReceiveCase1Pos.Text = cboReceiveCase1Name.Text2
   If cboReceiveCase1Name.Text = "" Then GoTo BEFORE_EXIT
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboReceiveCase1Name.Text = cboReceiveCase2Name.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อเจ้าหน้าที่รับซองฯ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboReceiveCase1Name.Enabled Then cboReceiveCase1Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReceiveCase1Name_Click")
   Err.Raise gErrhandler.LastErrNo, "cboReceiveCase1Name_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboReceiveCase2Name_Change()
   txtReceiveCase2Pos.Text = cboReceiveCase2Name.Text2
End Sub

Private Sub cboReceiveCase2Name_Click()
   On Error GoTo ErrHandle
   txtReceiveCase2Pos.Text = cboReceiveCase2Name.Text2
   If cboReceiveCase2Name.Text = "" Then GoTo BEFORE_EXIT
   
   If mScreenMasterMode.Mode <> Add And _
      mScreenMasterMode.Mode <> edit Then GoTo BEFORE_EXIT
   
   If cboReceiveCase2Name.Text = cboReceiveCase1Name.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อเจ้าหน้าที่รับซองฯ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboReceiveCase2Name.Enabled Then cboReceiveCase2Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReceiveCase2Name_Click")
   Err.Raise gErrhandler.LastErrNo, "cboReceiveCase2Name_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboVAT_Click()
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim GridRow As Long
   Dim pData(CONST_EX1_COL_COUNT) As String
   Dim i As Long
   Dim sLast_price As String
   Dim sLast_price_novat As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then

      If cboVAT.listindex = 2 Then
         txtVAT.Text = "0"
         txtVAT.Enabled = False
      Else
         txtVAT.Enabled = True
         If Not Get_Vat Then
            If mskDate(0).Text <> gConstMskDate Then
               txtVAT.Text = "0"
            End If
         End If
      End If
   End If
        
   If cboProcureType.listindex = 3 Then 'EA2
      If mCArray2.ItemCount > 0 Then
         If cboVAT.listindex = 0 Then
            SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
            txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         ElseIf cboVAT.listindex = 1 Then
            SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2) + ((CDbl_EX(mTot_quotation_price_ex2) * CDbl_EX(Trim$(txtVAT.Text))) / 100), 2, True)
            txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         ElseIf cboVAT.listindex = 2 Then
            SmartTextBox6.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
            txtTOT_AMOUNT_NOVAT2.Text = Format_Number(CDbl_EX(mTot_quotation_price_ex2), 2, True)
         End If
      End If
   Else
      If mCArray.ItemCount > 0 Then
         If cboVAT.listindex = 0 Then
            txtTotQuotationPrice.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
            txtTOT_AMOUNT_NOVAT.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
         ElseIf cboVAT.listindex = 1 Then
            txtTotQuotationPrice.Text = Format_Number(CDbl_EX(mTot_quotation_price) + ((CDbl_EX(mTot_quotation_price) * CDbl_EX(Trim$(txtVAT.Text))) / 100), 2, True)
            txtTOT_AMOUNT_NOVAT.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
         ElseIf cboVAT.listindex = 2 Then
            txtTotQuotationPrice.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
            txtTOT_AMOUNT_NOVAT.Text = Format_Number(CDbl_EX(mTot_quotation_price), 2, True)
         End If
      End If
   End If
    
   'กรณีเคสจัดซื้อจะมี ราคาซื้อครั้งหลังสุด
   If mCArray.ItemCount > 0 Then
      If cboVAT.listindex = 2 Or cboVAT.listindex = 1 Then
         For i = 0 To mLAST_PRICE_ROW_COUNT - 1
            iRow = i + 1
            mCArray.data(GrdEX1.RowIndex(iRow), CONST_EX1_LAST_PRICE) = Format_Number((mLAST_PRICE_NOVAT(i + 1)), 2, True)
            mCArray.data(GrdEX1.RowIndex(iRow), CONST_EX1_LAST_PRICE_NOVAT) = Format_Number((mLAST_PRICE_NOVAT(i + 1)), 2, True)
         Next
      Else
         For i = 0 To mLAST_PRICE_ROW_COUNT - 1
            iRow = i + 1
            sLast_price = Format_Number((mLAST_PRICE(i + 1)), 2, True)
            If mScreenMasterMode.Mode = edit Then
               sLast_price_novat = Format_Number((mLAST_PRICE_NOVAT(i + 1)), 2, True)

               If CDbl_EX(sLast_price) = CDbl_EX(sLast_price_novat) And mVAT_TYPE = "N" Then
                  sLast_price = Format_Number((CDbl_EX(sLast_price_novat) + ((CDbl_EX(sLast_price_novat) * CDbl_EX(txtVAT.Text)) / 100)), 2, True)
               End If
            End If

            mCArray.data(GrdEX1.RowIndex(iRow), CONST_EX1_LAST_PRICE) = sLast_price
            mCArray.data(GrdEX1.RowIndex(iRow), CONST_EX1_LAST_PRICE_NOVAT) = sLast_price_novat
         Next
      End If
          
      mCGridEx.Rebind
   End If
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboVAT_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd1_Click(Index As Integer)
   On Error GoTo ErrHandle
   Dim Errcode As Long
   Dim objFrmEMSS630 As frmEMSS630
   Dim objFrmEMSS641 As frmEMSS641

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0
         If Option1(0).value = True Then
            Call mcArrayF104_Left.init(CONST_F104_LEFT_COL_COUNT)
            Call mcArrayF104_Right.init(CONST_F104_RIGHT_COL_COUNT)
            If Not Load_F104_Master(Errcode, mcArrayF104_Left, mcArrayF104_Right) Then GoTo BEFORE_EXIT
            If mcArrayF104_Left.ItemCount = 0 Then
               Call GetResMsg(0, "เอกสารพ.1-04 ได้ถูกเลือกไปหมดแล้ว", , vbInformation, MSG_TITLE_INFORMATION)
               GoTo BEFORE_EXIT
            End If
               
            Set objFrmEMSS630 = New frmEMSS630
            objFrmEMSS630.gCase = Add
            Set objFrmEMSS630.gArrayF104_Left = mcArrayF104_Left
            Set objFrmEMSS630.gArrayF104_Right = mcArrayF104_Right
            Load objFrmEMSS630
            objFrmEMSS630.Show vbModal
            If Not objFrmEMSS630.gCanCelLoadForm Then
               If Not Load_LstMultiF104_D() Then GoTo BEFORE_EXIT
               Call PutData
               cboProcureType.Enabled = False
               Option1(0).Visible = True
               Option1(0).Enabled = False
               Option1(2).Visible = True
               Option1(2).Enabled = False
               Frame6.Visible = True
               If Frame6.Enabled Then
                  mLock.UnlockUI
                  txtQuotation.SetFocus
               End If
               mF104_CHOOSE = True
            End If
            Unload objFrmEMSS630
         ElseIf Option1(2).value = True Then
            'Call ShowPopUp020
            Call mcArrayF020_Left.init(CONST_F020_LEFT_COL_COUNT)
            Call mcArrayF020_Right.init(CONST_F020_RIGHT_COL_COUNT)
            If Not Load_F020_Master(Errcode, mcArrayF020_Left, mcArrayF020_Right) Then GoTo BEFORE_EXIT
            If mcArrayF020_Left.ItemCount = 0 Then
               Call GetResMsg(0, "เอกสารพ.20 ได้ถูกเลือกไปหมดแล้ว", , vbInformation, MSG_TITLE_INFORMATION)
               GoTo BEFORE_EXIT
            End If

            Set objFrmEMSS641 = New frmEMSS641
            Set objFrmEMSS641.gArrayF020_Left = mcArrayF020_Left
            Set objFrmEMSS641.gArrayF020_Right = mcArrayF020_Right
            Load objFrmEMSS641
            objFrmEMSS641.Show vbModal
            If objFrmEMSS641.DialogResult = vbOK Then
               If Not Load_LstMultiF020_D() Then GoTo BEFORE_EXIT
               Call PutData
               cboProcureType.Enabled = False
               Option1(0).Visible = True
               Option1(0).Enabled = False
               Option1(2).Visible = True
               Option1(2).Enabled = False
               Frame6.Visible = True
               If Frame6.Enabled Then
                  mLock.UnlockUI
                  txtQuotation.SetFocus
               End If
               mF020_CHOOSE = True
            End If
            Unload objFrmEMSS641
         End If
      
      Case 1
         ShowPopUpEa2
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd2_Click()
   On Error GoTo ErrHandle
   Dim iRow As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iRow = GrdEX1.row
   
   If Not Validate_DataDetail(0) Then GoTo BEFORE_EXIT
   
   If mScreenMasterMode.Mode = Add Then
      If Not CheckStockF101 Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call EditData
   
   mLock.UnlockUI
   GrdEX1.SetFocus
   GrdEX1.row = iRow
      
   GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd2_Click")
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
   
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   Call mCArray2.Clear
   Call mCGridEx2.DataClear
   Call mCGridEx2.Rebind
   Call ClearField(3)
   Call ClearField(4)
   mcArrayF020_Left.Clear
   mcArrayF020_Right.Clear
   mcArrayF104_Left.Clear
   mcArrayF104_Right.Clear
      
   mScreenMasterMode.Mode = Add
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   
   Combo2(0).listindex = 0
   Combo2(1).listindex = 0
   Combo2(2).listindex = 0
   mLock.UnlockUI
     
   '08/04/2548
   If Not Get_Vat Then
      If mskDate(0).Text <> gConstMskDate Then
         txtVAT.Text = "0"
      End If
   End If
   '08/04/2548
     
   'cbobuy.SetFocus
   If txtf101_no.Enabled Then txtf101_no.SetFocus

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

Private Sub cmdCancelReqReserved_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lngErrCode As Long
   Dim strDocNo As String
   
   mServiceOption = ACC_SERVICE_OPTION_CANCEL
   
   If Not UpdateF101AccStatus Then
      GoTo BEFORE_EXIT
   End If

   strDocNo = txtf101_no.Text
   
   If Not LoadData(lngErrCode, strDocNo) Then
      GoTo BEFORE_EXIT
   End If

   mScreenMasterMode.Mode = Ready
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call PutData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelReqReserved_Click")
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
   Dim Errcode As Long
   If mScreenMasterMode.Mode = Add Then
      Call ClearField(0)
      mCArray.Clear
      mCGridEx.DataClear
      mCArray2.Clear
      mCGridEx2.DataClear
      mScreenMasterMode.Mode = Initial
      Combo2(0).listindex = 0
      Combo2(1).listindex = 0
      Combo2(2).listindex = 0
      mcArrayF020_Left.Clear
      mcArrayF020_Right.Clear
      mcArrayF104_Left.Clear
      mcArrayF104_Right.Clear
   ElseIf mScreenMasterMode.Mode = edit Then
      mScreenMasterMode.Mode = Ready
      'sF101_NO = Trim$(txtf101_no.Text)
      sF101_NO = OldF101_NO
      OldF101_NO = ""
      If Trim$(txtf101_no.Text) = "" Then txtf101_no.Text = sF101_NO
      If Not Validate_DataDoc_no Then GoTo BEFORE_EXIT
      If Not LoadData(Errcode, sF101_NO) Then
         mLock.UnlockUI
         txtf101_no.SetFocus
         GoTo BEFORE_EXIT
      End If
      Call PutData
      mScreenMasterMode.Mode = Ready
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      GoTo BEFORE_EXIT
   Else
      mScreenMasterMode.Mode = Initial
   End If
   'taweewat 12/05/2004 clear  mcArrayF104_Right
   mcArrayF104_Right.Clear
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   mLock.UnlockUI
   If txtf101_no.Enabled Then txtf101_no.SetFocus
   mF104_CHOOSE = False

BEFORE_EXIT:
   '   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   '   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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
   
   If MsgBox("ยืนยันการลบข้อมูลเอกสาร พ. 1-01", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   mScreenMasterMode.Mode = Initial
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   txtf101_no.Text = ""
   mLock.UnlockUI
   cboVAT.listindex = 0
   cboModule.listindex = 0
   If txtf101_no.Enabled Then txtf101_no.SetFocus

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   OldF101_NO = Trim$(txtf101_no.Text)
   
   mScreenMasterMode.Mode = edit
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   'Call Chk_Enable_Cmd_Detail
   '   Call PutData
   '   mEF020_no = Trim$(txtF020_no.Text)
   '   txtPrice_eva.SetFocus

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
   Set mLock = New clsLockUI
   Call mLock.init(Me)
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

Private Sub cmdPrint2_Click()
   On Error GoTo ErrHandle
   'Dim mclsArray As ClsReport
   Dim sCoh_no As String
   'Dim errcode As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   '#############  Load Form Report Type ################
   Dim frmReportType As frmEMSS602p
   Set frmReportType = New frmEMSS602p
   'frmReportType.gReportCode = "EMSFA08"
   frmReportType.Show vbModal
   
   If Not frmReportType.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   If frmReportType.P_DATA_FLAG = "T" Then
      Call PreviewRptEMSF606
   ElseIf frmReportType.P_DATA_FLAG = "G" Then
      Call PreviewRptEMSF607
   End If
   
   '#############  Load Form Preview ################
   
   
'
'
'   Load frmPreview
'   Set mclsArray = New clsRptEMSF607
'
'   Set mclsArray.VSPrinter = frmPreview.mSVSP
'
'   Call mclsArray.AddParam(mStack.F101_ID, "F101_ID")
'
'   If Option1(0).value = True Then
'      Call mclsArray.AddParam(gProcureType.IntOrg, "PROCURE_TYPE")
'   ElseIf Option1(2).value = True Then
'      Call mclsArray.AddParam(gProcureType.OverOrg, "PROCURE_TYPE")
'   Else
'      Call mclsArray.AddParam(gProcureType.Private, "PROCURE_TYPE")
'   End If
'
'   Select Case cboProcureType.listindex
'      Case 0
'         Call mclsArray.AddParam(gFlagForRepair.Repair, "REQ_TYPE")
'      Case 1, 2
'         Call mclsArray.AddParam(gFlagForRepair.Stock, "REQ_TYPE")
'      Case 3
'         Call mclsArray.AddParam(gFlagForRepair.Private, "REQ_TYPE")
'   End Select
'
'   '############# Preview Report ################
'   If Not mclsArray.Previews(errcode) Then GoTo BEFORE_EXIT
'
'   '############# Show Report ################
'
'   Call Openform_Child(frmPreview, frmMain.hwnd, False)

'=== New ===
'    Load frmPreview
'   Set mclsArray = New clsRptEMSF607
'
'   Set mclsArray.VSPrinter = frmPreview.mSVSP
'
'   Call mclsArray.AddParam(mStack.F101_ID, "F101_ID")
'
'   If Option1(0).value = True Then
'      Call mclsArray.AddParam(gProcureType.IntOrg, "PROCURE_TYPE")
'   ElseIf Option1(2).value = True Then
'      Call mclsArray.AddParam(gProcureType.OverOrg, "PROCURE_TYPE")
'   Else
'      Call mclsArray.AddParam(gProcureType.Private, "PROCURE_TYPE")
'   End If
'
'   Select Case cboProcureType.listindex
'      Case 0
'         Call mclsArray.AddParam(gFlagForRepair.Repair, "REQ_TYPE")
'      Case 1, 2
'         Call mclsArray.AddParam(gFlagForRepair.Stock, "REQ_TYPE")
'      Case 3
'         Call mclsArray.AddParam(gFlagForRepair.Private, "REQ_TYPE")
'   End Select
'
'   Set frmGFMIS.ClsReport = mclsArray
'   frmGFMIS.gReportCode = "EMSF607"
'   frmGFMIS.Show vbModal
   '=== End New ===

BEFORE_EXIT:
   'If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   'If Not mclsArray Is Nothing Then Set mclsArray = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI

   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub PreviewRptEMSF606()
Dim mclsArray As ClsReport
Dim Errcode As Long

   Load frmPreview
   Set mclsArray = New clsRptEMSF606

   Set mclsArray.VSPrinter = frmPreview.mSVSP

   Call mclsArray.AddParam(mStack.F101_ID, "F101_ID")
     
   '############# Preview Report ################
   If Not mclsArray.Previews(Errcode) Then GoTo BEFORE_EXIT
   
   '############# Show Report ################
   
   Call Openform_Child(frmPreview, frmMain.hWnd, False)
   
BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mclsArray Is Nothing Then Set mclsArray = Nothing

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PreviewRptEMSF606")
   Err.Raise gErrhandler.LastErrNo, "PreviewRptEMSF606", gErrhandler.LastErrMsg
End Sub

Private Sub PreviewRptEMSF607()
Dim mclsArray As ClsReport
Dim Errcode As Long

   Load frmPreview
   Set mclsArray = New clsRptEMSF607

   Set mclsArray.VSPrinter = frmPreview.mSVSP

   Call mclsArray.AddParam(mStack.F101_ID, "F101_ID")

   If Option1(0).value = True Then
      Call mclsArray.AddParam(gProcureType.IntOrg, "PROCURE_TYPE")
   ElseIf Option1(2).value = True Then
      Call mclsArray.AddParam(gProcureType.OverOrg, "PROCURE_TYPE")
   Else
      Call mclsArray.AddParam(gProcureType.Private, "PROCURE_TYPE")
   End If

   Select Case cboProcureType.listindex
      Case 0
         Call mclsArray.AddParam(gFlagForRepair.Repair, "REQ_TYPE")
      Case 1, 2
         Call mclsArray.AddParam(gFlagForRepair.Stock, "REQ_TYPE")
      Case 3
         Call mclsArray.AddParam(gFlagForRepair.Private, "REQ_TYPE")
   End Select
     
   '############# Preview Report ################
   If Not mclsArray.Previews(Errcode) Then GoTo BEFORE_EXIT
   
   '############# Show Report ################
   
   Call Openform_Child(frmPreview, frmMain.hWnd, False)
   
BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mclsArray Is Nothing Then Set mclsArray = Nothing

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PreviewRptEMSF607")
   Err.Raise gErrhandler.LastErrNo, "PreviewRptEMSF607", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle
   Dim mclsArray As ClsReport
   Dim sCoh_no As String
   Dim Errcode As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF601
   
   Set mclsArray.VSPrinter = frmPreview.mSVSP

   Call mclsArray.AddParam(txtf101_no.Text, "F101_NO")
   Call mclsArray.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
   Call mclsArray.AddParam(gUser.Org_ID, "ORG_ID")
   
   '############# Preview Report ################
   If Not mclsArray.Previews(Errcode) Then GoTo BEFORE_EXIT
   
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

Private Sub cmdReqReserved_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lngErrCode As Long
   Dim strDocNo As String
   
   mServiceOption = ACC_SERVICE_OPTION_APPROVE
   
   If Not UpdateF101AccStatus Then
      GoTo BEFORE_EXIT
   End If
   
   strDocNo = txtf101_no.Text
   
   If Not LoadData(lngErrCode, strDocNo) Then
      GoTo BEFORE_EXIT
   End If
   
   mScreenMasterMode.Mode = Ready
   Call SetMode(Me, mScreenMasterMode.Mode)
   Call SetButton_UI(mScreenMasterMode.Mode)
   Call PutData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReqReserved_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   Dim strHaveDataCommit2 As String
   Dim strHaveDataCommit3 As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Errcode As Long
   Dim sF101_NO As String

   OLD_lCLICKED_TAB = lCLICKED_TAB

   If Not Validate_DataMaster Then GoTo BEFORE_EXIT
   If Not Validate_DataDataInGrid Then GoTo BEFORE_EXIT
   If Not ValidateComboOfficer Then GoTo BEFORE_EXIT
   
   'Call SetSelectedAllTab(TAB_COMMITEEE_G1, True)
   'SmartTab1.Selected(TAB_COMMITEEE_G1) = True
   strHaveDataCommit2 = ""
   If Not Validate_CommitNamePos2(strHaveDataCommit2) Then
      OLD_lCLICKED_TAB = TAB_COMMITEEE_G1
      GoTo BEFORE_EXIT
   End If
   
   'Call SetSelectedAllTab(TAB_COMMITEEE_G2, True)
   'SmartTab1.Selected(TAB_COMMITEEE_G2) = True
   strHaveDataCommit3 = ""
   If Not Validate_CommitNamePos3(strHaveDataCommit3) Then
      OLD_lCLICKED_TAB = TAB_COMMITEEE_G2
      GoTo BEFORE_EXIT
   End If

   If cboVAT.listindex = 0 Then
      m602_VAT_TYPE = "V"
   ElseIf cboVAT.listindex = 1 Then
      m602_VAT_TYPE = "E"
   ElseIf cboVAT.listindex = 2 Then
      m602_VAT_TYPE = "N"
   End If

   If mScreenMasterMode.Mode = Add Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
      'new by Taweewat 25/05/2547
      sF101_NO = Trim$(txtf101_no.Text)
      If Not Validate_DataDoc_no Then GoTo BEFORE_EXIT
      If Not LoadData(Errcode, sF101_NO) Then
         mLock.UnlockUI
         txtf101_no.SetFocus
         GoTo BEFORE_EXIT
      End If
      mScreenMasterMode.Mode = Ready
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      '***start new code 25/03/2004***
      '   mScreenMasterMode.Mode = Initial
      '   Call SetMode(Me, mScreenMasterMode.Mode)
      '   Call SetButton_UI(mScreenMasterMode.Mode)
      '   Call ClearField(0)
      '   Call mCArray.Clear
      '   Call mCGridEx.DataClear
      '   Call mCGridEx.Rebind
      Call mcArrayF104_Right.Clear
      'Call mCArray3.Clear
      Call PutData
      '***end new code 25/03/2004***
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
      '***start new code 25/03/2004***
      sF101_NO = Trim$(txtf101_no.Text)
      If Not Validate_DataDoc_no Then GoTo BEFORE_EXIT
      If Not LoadData(Errcode, sF101_NO) Then
         mLock.UnlockUI
         txtf101_no.SetFocus
         GoTo BEFORE_EXIT
      End If
      mScreenMasterMode.Mode = Ready
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      Call PutData
   End If
   mLock.UnlockUI
   txtf101_no.SetFocus

   '***end new code 25/03/2004***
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
   Call ShowPopUp101
   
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

Private Sub cmdView_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case 0
         Call ShowPopUp101
         mLock.UnlockUI
         txtf101_no.SetFocus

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

Private Sub mskDate_Change(Index As Integer)
   On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtExpectPrice_LostFocus()
   On Error GoTo ErrHandle
   Dim strTEMP As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtExpectPrice.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtExpectPrice.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วงเงินที่จะซื้อ/จ้าง", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtExpectPrice.Enabled = True
      txtExpectPrice.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtExpectPrice.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วงเงินที่จะซื้อ/จ้าง", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtExpectPrice.Enabled = True
      txtExpectPrice.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      If Trim$(txtExpectPrice.Text) <> "" Then
         txtExpectPrice.Text = Format_Number(Trim$(txtExpectPrice.Text), 2, True)
      Else
         txtQuotation.Text = ""
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtExpectPrice_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_No_Change()
   On Error GoTo ErrHandle

   If mScreenMasterMode.Mode = Initial Or mScreenMasterMode.Mode = Ready Then
      mOld_Doc_no = ""
      mScreenMasterMode.Mode = Initial
      Call SetMode(Me, mScreenMasterMode.Mode)
      Call SetButton_UI(mScreenMasterMode.Mode)
      Call ClearField(1)
      
      If mCArray.ItemCount > 0 Then
         Call mCArray.Clear
         Call mCGridEx.DataClear
         Call mCGridEx.Rebind
      End If
      
      If mCArray2.ItemCount > 0 Then
         Call mCArray2.Clear
         Call mCGridEx2.DataClear
         Call mCGridEx2.Rebind
      End If
      
   ElseIf mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtf101_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuotation_Change()
   On Error GoTo ErrHandle

   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      txtSumQuotationPrice.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuotation_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuotation_LostFocus()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmp_price As String

   If Trim$(txtQuotation.Text) = "" Then GoTo BEFORE_EXIT
   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = edit Then
      'If Not Validate_DataDetail(0) Then GoTo BEFORE_EXIT
      If Trim$(txtQuotation.Text) <> "" Then
         tmp_price = Format_Number(Trim$(txtQuotation.Text), 2, True)
         If Len(tmp_price) > 12 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่สืบทราบ หน่วยละ", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtQuotation.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Not IsNumeric(txtQuotation.Text) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่สืบทราบ หน่วยละ", "กรุณาระบุแต่ตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtQuotation.SetFocus
            GoTo BEFORE_EXIT
         End If
         txtQuotation.Text = Format_Number(Trim$(txtQuotation.Text), 2, True)
         If (Trim$(txtAmount.Text) = "" Or Trim$(txtQuotation.Text) = "") Then
            txtSumQuotationPrice.Text = ""
         Else
            txtSumQuotationPrice.Text = Format_Number((val(Format_Number(Trim$(txtQuotation.Text), 2, False)) * val(Trim$(txtAmount.Text))), 2, True)
         End If
      Else
         txtQuotation.Text = ""
         txtSumQuotationPrice.Text = ""
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtQuotation_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtVAT_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   
   If KeyAscii = 13 Then
   
      If Trim$(txtVAT.Text) <> "" And IsNumeric(txtVAT.Text) Then
         Call PutData
      End If
        
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVAT_KeyPress")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataDataInGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtVAT_LostFocus()
   On Error GoTo ErrHandle

   If Trim$(txtVAT.Text) <> "" And IsNumeric(txtVAT.Text) Then
      Call PutData
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVAT_LostFocus")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataDataInGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtf101_no_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim Errcode As Long

   If KeyCode = vbKeyReturn Then
   
      If Not CheckKeyDown_Permission(cmdView(0).tag, KeyCode) Then
         GoTo BEFORE_EXIT
      End If
   
      If mScreenMasterMode.Mode = Add Then
         GoTo BEFORE_EXIT
      ElseIf mScreenMasterMode.Mode = Initial Or mScreenMasterMode.Mode = Ready Then
         If Trim$(txtf101_no.Text) <> "" Then
            If Trim$(mOld_Doc_no) <> Trim$(txtf101_no.Text) Then
               sF101_NO = Trim$(txtf101_no.Text)
               If Not Validate_DataDoc_no Then GoTo BEFORE_EXIT
               If Not LoadData(Errcode, sF101_NO) Then
                  mScreenMasterMode.Mode = Initial
                  Call SetMode(Me, mScreenMasterMode.Mode)
                  Call SetButton_UI(mScreenMasterMode.Mode)
                  mLock.UnlockUI
                  txtf101_no.SetFocus
                  mOld_Doc_no = ""
                  GoTo BEFORE_EXIT
               End If
               Call PutData
               mScreenMasterMode.Mode = Ready
               Call SetMode(Me, mScreenMasterMode.Mode)
               Call SetButton_UI(mScreenMasterMode.Mode)
               mOld_Doc_no = Trim$(txtf101_no.Text)
            End If
         End If
      Else
         SendKeys "{TAB}"
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtf101_no_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
