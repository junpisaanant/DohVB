VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS279 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form2"
   ClientHeight    =   7260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11745
   LinkTopic       =   "Form2"
   ScaleHeight     =   7260
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4800
      TabIndex        =   20
      Top             =   6615
      Width           =   1145
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3600
      TabIndex        =   19
      Top             =   6615
      Width           =   1145
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9330
      TabIndex        =   23
      Top             =   6615
      Width           =   1145
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2400
      TabIndex        =   18
      Top             =   6615
      Width           =   1145
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1200
      TabIndex        =   17
      Top             =   6615
      Width           =   1145
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   16
      Top             =   6615
      Width           =   1145
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6570
      Left            =   0
      TabIndex        =   26
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   9000
         Style           =   1  'Graphical
         TabIndex        =   65
         TabStop         =   0   'False
         Top             =   750
         Visible         =   0   'False
         Width           =   315
      End
      Begin VB.Frame fraInformation 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1155
         Left            =   1740
         TabIndex        =   60
         Top             =   3240
         Visible         =   0   'False
         Width           =   9165
         Begin VB.Label lblInformation 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หลังจากได้รับการอนุมัติให้แก้ไขค่าเช่าแล้ว ให้แก้ไขค่าเช่า ตามขั้นตอน ดังนี้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   0
            TabIndex        =   64
            Top             =   0
            Width           =   5235
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "3. ทำการคำนวณค่าเช่าและส่งฝ่ายบัญชีใหม่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   840
            TabIndex        =   63
            Top             =   780
            Width           =   3165
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "2. ในกรณีต้องการแก้ไขส่วนลดหรือค่าปรับ ให้ทำการแก้ไขที่หน้าจอการคำนวณค่าเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   840
            TabIndex        =   62
            Top             =   510
            Width           =   5835
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "1. ทำการแก้ไขรายงานการปฏิบัติงานเครื่องจักร-ยานพาหนะให้ถูกต้อง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   840
            TabIndex        =   61
            Top             =   240
            Width           =   4755
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงชื่อขอแก้ไขค่าเช่า"
         Height          =   1485
         Left            =   1755
         TabIndex        =   53
         Top             =   4530
         Width           =   9555
         Begin EMS.ComboSelect cboLessorName 
            Height          =   315
            Left            =   6000
            TabIndex        =   12
            Top             =   330
            Width           =   2055
            _ExtentX        =   3625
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
            RoleName        =   "ผู้ให้เช่า"
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   2940
            Style           =   1  'Graphical
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1035
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   7170
            Style           =   1  'Graphical
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   1035
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   1770
            TabIndex        =   10
            Top             =   1035
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRenterPos 
            Height          =   315
            Left            =   1770
            TabIndex        =   9
            Top             =   675
            Width           =   2055
            _ExtentX        =   3625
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   6000
            TabIndex        =   14
            Top             =   1035
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtLessorPos 
            Height          =   315
            Left            =   6000
            TabIndex        =   13
            Top             =   675
            Width           =   2055
            _ExtentX        =   3625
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
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   1770
            TabIndex        =   8
            Top             =   315
            Width           =   2055
            _ExtentX        =   3625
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
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1050
            TabIndex        =   59
            Top             =   675
            Width           =   615
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   1050
            TabIndex        =   58
            Top             =   1035
            Width           =   615
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   5280
            TabIndex        =   57
            Top             =   1035
            Width           =   615
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   5280
            TabIndex        =   56
            Top             =   675
            Width           =   615
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ให้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   5040
            TabIndex        =   55
            Top             =   315
            Width           =   855
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1305
            TabIndex        =   54
            Top             =   315
            Width           =   360
         End
      End
      Begin VB.CommandButton cmdConfirm 
         Caption         =   "ยืนยันขอแก้ไข"
         Height          =   435
         Left            =   5550
         TabIndex        =   6
         Top             =   2745
         Width           =   1410
      End
      Begin VB.CheckBox chkAdjN 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ไม่อนุมัติ"
         Enabled         =   0   'False
         Height          =   285
         Left            =   8790
         TabIndex        =   3
         Top             =   360
         Width           =   1320
      End
      Begin VB.CheckBox chkAdjY 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อนุมัติ"
         Enabled         =   0   'False
         Height          =   285
         Left            =   7800
         TabIndex        =   2
         Top             =   360
         Width           =   915
      End
      Begin EMS.SmartTextBox txtAdjCause 
         Height          =   1140
         Left            =   1755
         TabIndex        =   5
         Top             =   1575
         Width           =   9555
         _ExtentX        =   16854
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         MultiLine       =   -1  'True
         ScrollBars      =   2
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6090
         Style           =   1  'Graphical
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin VB.CommandButton cmdRentDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3825
         Style           =   1  'Graphical
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   765
         Width           =   315
      End
      Begin VB.CommandButton cmdAdjDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3825
         Style           =   1  'Graphical
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin EMS.SmartTextBox txtAdjDocNo 
         Height          =   315
         Left            =   1770
         TabIndex        =   0
         Top             =   360
         Width           =   2025
         _ExtentX        =   3572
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
      Begin EMS.SmartTextBox txtRentDocNo 
         Height          =   315
         Left            =   1755
         TabIndex        =   4
         Top             =   765
         Width           =   2025
         _ExtentX        =   3572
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
      Begin EMS.SmartTextBox txtRenterDesc 
         Height          =   315
         Left            =   3555
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   1170
         Width           =   2850
         _ExtentX        =   5027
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
      Begin EMS.SmartTextBox txtRenterOrgCode 
         Height          =   315
         Left            =   7830
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   1170
         Width           =   585
         _ExtentX        =   1032
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtRenterType 
         Height          =   315
         Left            =   1755
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   1170
         Width           =   1125
         _ExtentX        =   1984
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
      Begin EMS.SmartTextBox txtRenterCode 
         Height          =   315
         Left            =   2925
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   1170
         Width           =   585
         _ExtentX        =   1032
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtRenterOrgName 
         Height          =   315
         Left            =   8460
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   1170
         Width           =   2850
         _ExtentX        =   5027
         _ExtentY        =   556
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   4905
         TabIndex        =   1
         Top             =   360
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   7830
         TabIndex        =   43
         Top             =   765
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14737632
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtInstalNo 
         Height          =   315
         Left            =   4905
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   765
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtCreateUser 
         Height          =   315
         Left            =   675
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   6165
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   3555
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   6165
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtUpdateUser 
         Height          =   315
         Left            =   6570
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   6165
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9660
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   6165
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         Alignment       =   2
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
      Begin VB.CommandButton cmdReject 
         Caption         =   "ยกเลิกขอแก้ไข"
         Height          =   435
         Left            =   5550
         TabIndex        =   7
         Top             =   2745
         Width           =   1410
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   9060
         TabIndex        =   66
         Top             =   810
         Width           =   2265
      End
      Begin VB.Label Label6 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   255
         Left            =   5850
         TabIndex        =   52
         Top             =   6210
         Width           =   735
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   255
         Left            =   8625
         TabIndex        =   51
         Top             =   6210
         Width           =   990
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   255
         Left            =   2835
         TabIndex        =   50
         Top             =   6210
         Width           =   675
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   255
         Index           =   0
         Left            =   135
         TabIndex        =   49
         Top             =   6210
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Index           =   9
         Left            =   6540
         TabIndex        =   34
         Top             =   1170
         Width           =   1260
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   8
         Left            =   4365
         TabIndex        =   33
         Top             =   360
         Width           =   480
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิงสัญญาเช่าเลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   6
         Left            =   270
         TabIndex        =   32
         Top             =   765
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวดที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   4470
         TabIndex        =   31
         Top             =   765
         Width           =   375
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   " วันที่ส่งฝ่ายบัญชี"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   6450
         TabIndex        =   30
         Top             =   765
         Width           =   1350
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เช่า"
         Height          =   195
         Index           =   3
         Left            =   1365
         TabIndex        =   29
         Top             =   1170
         Width           =   360
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สาเหตุที่ขอแก้ไขค่าเช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   150
         TabIndex        =   28
         Top             =   1575
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เอกสาร"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   0
         Left            =   840
         TabIndex        =   27
         Top             =   360
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10510
      TabIndex        =   24
      Top             =   6615
      Width           =   1145
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10510
      TabIndex        =   25
      Top             =   6615
      Width           =   1145
   End
   Begin VB.CommandButton cmdAppr 
      Caption         =   "อนุมัติ"
      Height          =   375
      Left            =   6000
      TabIndex        =   22
      Top             =   6615
      Width           =   1145
   End
   Begin VB.CommandButton cmdCancelAppr 
      Caption         =   "ยกเลิกอนุมัติ"
      Height          =   375
      Left            =   6000
      TabIndex        =   21
      Top             =   6615
      Width           =   1260
   End
End
Attribute VB_Name = "frmEMSS279"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS279"
Private Const SCREEN_ID = "EMSS279"
Private Const TITLE_NAME = "การขอแก้ไขค่าเช่า"
Private iMode As Enum_ScrMode
Private Const CD_DOC_DATE = 0
Private Const CD_SEND_DATE = 1
Private Const CD_RENTER_DATE = 2
Private Const CD_LESSOR_DATE = 3

Private mInstaId As String
Private mAdjRentId As String
Private BUDGET_EQUIP_TYPE As String
Private mRenterType As String
Private mAdjStatus As String
Private mEditFlag As String
Private mOldDocNo As String


Private Sub cboLessorName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtLessorPos.Text = cboLessorName.Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboLessorName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboLessorName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtLessorPos.Text = cboLessorName.Text2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboLessorName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkAdjN_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If chkAdjN.value = "1" Or chkAdjN.value = "-1" Then
      chkAdjY.value = 0
   Else
      chkAdjY.value = 1
   End If
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkAdjN_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkAdjY_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If chkAdjY.value = "1" Or chkAdjY.value = "-1" Then
      chkAdjN.value = 0
   Else
      chkAdjN.value = 1
   End If
   
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkAdjY_Click")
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

   iMode = Add
   Call ClearAllField
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mLock.UnlockUI
   If txtAdjDocNo.Enabled Then txtAdjDocNo.SetFocus
   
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



Private Sub cmdRentDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS282
   Set frm = New frmEMSS282
   frm.DEFAULT_ORG = True
   frm.show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   txtRentDocNo.Text = frm.DOC_NO
   mInstaId = frm.INSTAL_ID
   txtInstalNo.Text = frm.INSTAL_NO
   mRenterType = frm.RENTER_TYPE
   
  
   Select Case mRenterType
      Case "A": txtRenterType.Text = "กรมทางหลวง"
      Case "B": txtRenterType.Text = "หน่วยงานราชการอื่น"
      Case "C": txtRenterType.Text = "เอกชนนิติบุคคล"
      Case "D": txtRenterType.Text = "บุคคลธรรมดา"
   End Select

   
   txtRenterCode.Text = frm.RENTER_CODE
   txtRenterDesc.Text = frm.RENTER_FIRST_NAME
   
   txtRenterOrgName.Text = frm.RENT_ORG_NAME
   txtRenterOrgCode.Text = frm.RENT_ORG_CODE
   
   txtRenterName.Text = frm.SIGN_RENTER_NAME
   txtRenterPos.Text = frm.SIGN_RENTER_POS
   cboLessorName.Text = frm.SIGN_LESSOR_NAME
   txtLessorPos.Text = frm.SIGN_LESSOR_POS
   
   mskDate(CD_SEND_DATE).Text = frm.SENDER_DATE
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAppr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetMode(Me, iMode)
   iMode = Flag
   chkAdjN.Enabled = True
   chkAdjY.Enabled = True
   cmdAppr.Enabled = False
   cmdEdit.Visible = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAppr_Click")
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
      iMode = Initial
      Call ClearAllField
   ElseIf iMode = edit Or iMode = Flag Then
      txtAdjDocNo.Text = mOldDocNo
      iMode = Ready
      Call GetData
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

Private Sub cmdCancelAppr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not CancelApprAdj Then GoTo BEFORE_EXIT
   
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelAppr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS292
   Set frm = New frmEMSS292
   
   frm.show vbModal
   fraInformation.Visible = True
   
   mEditFlag = "2"
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
         
   If Not DeleteData Then GoTo BEFORE_EXIT
   Call ClearAllField
   iMode = Initial
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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


Private Sub cmdAdjDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not SearchClick Then GoTo BEFORE_EXIT
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdjDocNo_Click")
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



   iMode = edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mEditFlag = "1"
   mLock.UnlockUI
   txtAdjDocNo.SetFocus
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   Dim mVSP As SVSP
   Dim clsRep As clsRptEMSF206
   Set clsRep = New clsRptEMSF206
   
   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   
   Set clsRep.clsReport_VSPrinter = mVSP
'   Set clsRep.aData = mArray
'   clsRep.ReporterDate = mskDate.Text
'   clsRep.ReporterName = txtReporterPos.Text
'   clsRep.ReporterPos = cboReportName.Text
   
   If clsRep.Previews(0) Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   End If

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

Private Sub cmdReject_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mEditFlag = "3"
   fraInformation.Visible = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReject_Click")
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


   Call MycmdSave_Click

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

Private Sub MycmdSave_Click()
On Error GoTo ErrHandle
      
   If Not ValidateData Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   ElseIf iMode = Flag Then
      If Not ApprAdj Then GoTo BEFORE_EXIT
   End If
   iMode = Ready
   Call GetData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdSave_Click")
   Err.Raise gErrhandler.LastErrNo, "MyCmdSave_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not SearchClick Then GoTo BEFORE_EXIT
   Call GetData
   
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



Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID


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
   
   Me.tag = SCREEN_ID & "-" & gCurrBudgetEquipType
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdAppr.tag = "APPROVE"
   cmdCancelAppr.tag = "CANCEL"
   cmdAdjDocNo.tag = "SEARCH"

   Call InitForm_Style(Me, True, True, True)
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType

   cmdDate(CD_DOC_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_RENTER_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_LESSOR_DATE).Picture = LoadResPicture("CALENDAR", 0)

   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   cboLessorName.Clone = gCboOfficer
   cboLessorName.LockLevel = cbsOffice
   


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



Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtAdjDocNo.Name Then
               obj.Locked = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = False
               If obj.Name = mskDate(0).Name Then
                  cmdDate(obj.Index).Enabled = False
               End If
            End If
         Next obj
         cmdAdjDocNo.Enabled = cBoolTag(cmdAdjDocNo.tag)
         cmdRentDocNo.Enabled = False
         cmdReject.Enabled = False
         cmdConfirm.Enabled = False
         cmdCancelAppr.Enabled = False
         cmdAppr.Enabled = False
         cmdAppr.Visible = False
         chkAdjN.Enabled = False
         chkAdjY.Enabled = False
         
      Case Add
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
 
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = True
               If obj.Name = mskDate(0).Name Then
                  cmdDate(obj.Index).Enabled = True
               End If
            End If
         Next obj
         cmdAdjDocNo.Enabled = False
         cmdRentDocNo.Enabled = True
         cmdReject.Enabled = False
         cmdConfirm.Enabled = False
         cmdCancelAppr.Enabled = False
         cmdAppr.Enabled = False
         chkAdjN.Enabled = False
         chkAdjY.Enabled = False
         cmdAppr.Visible = False
         cmdCancelAppr.Visible = False
         cmdAppr.Visible = False
      Case edit
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False

            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = True
               If obj.Name = mskDate(0).Name Then
                  cmdDate(obj.Index).Enabled = True
               End If
            End If
         Next obj
         cmdAdjDocNo.Enabled = False
         cmdRentDocNo.Enabled = True
         cmdReject.Enabled = True
         cmdConfirm.Enabled = True
         cmdCancelAppr.Enabled = cBoolTag(cmdCancelAppr.tag)
         cmdAppr.Enabled = True And cBoolTag(cmdAppr.tag)
         chkAdjN.Enabled = False
         chkAdjY.Enabled = False
         cmdAppr.Visible = False

      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtAdjDocNo.Name Then
               obj.Locked = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.Enabled = False
               If obj.Name = mskDate(0).Name Then
                  cmdDate(obj.Index).Enabled = False
               End If
            End If
         Next obj
         cmdAdjDocNo.Enabled = cBoolTag(cmdAdjDocNo.tag)
         cmdRentDocNo.Enabled = False
         cmdReject.Enabled = False
         cmdConfirm.Enabled = False
         cmdCancelAppr.Enabled = False
         cmdAppr.Enabled = False
         chkAdjN.Enabled = False
         chkAdjY.Enabled = False
      
   End Select
   Call chkStatus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Private Function AddVar(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim docNo As String
Dim docDate As String
Dim adjCause  As String
Dim renterName  As String
Dim renterPos As String
Dim renterDate As String
Dim lessorName As String
Dim lessorPos As String
Dim lessorDate As String
Dim adjStatus As String


AddVar = False
 docNo = Trim$(txtAdjDocNo.Text)
 docDate = DateDMY2YMD(mskDate(CD_DOC_DATE).Text)
 adjCause = Trim$(txtAdjCause.Text)
 renterName = Trim$(txtRenterName.Text)
 renterPos = Trim$(txtRenterPos.Text)
 renterDate = DateDMY2YMD(mskDate(CD_RENTER_DATE).Text)
 lessorName = Trim$(cboLessorName.Text)
 lessorPos = Trim$(txtLessorPos.Text)
 lessorDate = DateDMY2YMD(mskDate(CD_LESSOR_DATE).Text)

'EDIT_FLAG
'1 = แก้ไขข้อมูล
'2 = ยืนยันขอแก้ไข
'3 = ยกเลิกยืนยันขอแก้ไข

   If chkAdjY.value = "1" Or chkAdjY.value = "-1" Then
      adjStatus = "Y"
   ElseIf chkAdjN.value = "1" Or chkAdjN.value = "-1" Then
      adjStatus = "N"
   End If


   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ADJ_RENT_ID", mAdjRentId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", docNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", docDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "INSTAL_ID", mInstaId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ADJ_CAUSE", adjCause) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_RENTER_NAME", renterName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_RENTER_POS", renterPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_RENTER_DATE", renterDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_LESSOR_NAME", lessorName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_LESSOR_POS", lessorPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SIGN_LESSOR_DATE", lessorDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "EDIT_FLAG", mEditFlag) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "ADJ_STATUS", adjStatus) Then GoTo BEFORE_EXIT

 AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim cls As clsValidateCboOfficer

ValidateData = False
   
   If Trim$(txtAdjDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่เอกสาร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAdjDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_DOC_DATE), True, , "วันที่เอกสาร", , False) Then
      mLock.UnlockUI
      mskDate(CD_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(mInstaId) = 0 Then
      MsgBox GetMsg(Invalid_Data, "อ้างอิงสัญญาเช่าเลขที่", "โปรดระบุใหม่"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRentDocNo.Enabled Then
         txtRentDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtAdjCause.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "สาเหตุที่ขอแก้ไขค่าเช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAdjCause.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRenterName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRenterName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtRenterPos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRenterPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CD_RENTER_DATE), True, , "ผู้เช่า ลงวันที่", , True) Then
      mLock.UnlockUI
      mskDate(CD_RENTER_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(CD_DOC_DATE).Text, mskDate(CD_RENTER_DATE).Text, "", "", True, False) Then
      Call GetResMsg(0, "วันที่ (ผู้เช่า) ต้องไม่น้อยกว่าลงวันที่สัญญาขอแก้ไขค่าเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(CD_RENTER_DATE).Enabled Then mskDate(CD_RENTER_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(cboLessorName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ให้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboLessorName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtLessorPos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ให้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLessorPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CD_LESSOR_DATE), True, , "ผู้ให้เช่า ลงวันที่", True, False) Then
      mLock.UnlockUI
      mskDate(CD_LESSOR_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not ValidateDateFromTo(mskDate(CD_DOC_DATE).Text, mskDate(CD_LESSOR_DATE).Text, "", "", True, False) Then
      Call GetResMsg(0, "วันที่ (ผู้ให้เช่า) ต้องไม่น้อยกว่าลงวันที่สัญญาขอแก้ไขค่าเช่า", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(CD_LESSOR_DATE).Enabled Then mskDate(CD_LESSOR_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsValidateCboOfficer
   cls.AddCombo cboLessorName

   If Not cls.Validate Then
      mLock.UnlockUI
      cboLessorName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mEditFlag = "2" Then
      If Not ValidateConfirmDoc Then GoTo BEFORE_EXIT
   End If
   
   If iMode = Flag Then
      If (chkAdjN.value = 0) And (chkAdjY.value = 0) Then
         Call GetResMsg(0, GetMsg(Missing_Data, "สถานะการอนุมัติ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         chkAdjY.SetFocus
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
Private Function ValidateConfirmDoc() As Boolean
On Error GoTo ErrHandle
ValidateConfirmDoc = False
   
   If Trim$(txtRenterName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRenterName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRenterPos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRenterPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CD_RENTER_DATE).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ลงชื่อ ผู้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(CD_RENTER_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_RENTER_DATE).Text, True) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่ลงชื่อ ผู้เช่า", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(CD_RENTER_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(cboLessorName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ให้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboLessorName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtLessorPos.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ให้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLessorPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CD_LESSOR_DATE).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ลงชื่อ ผู้ให้เช่า", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(CD_LESSOR_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_LESSOR_DATE).Text, True) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่ลงชื่อ ผู้ให้เช่า", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(CD_LESSOR_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   
ValidateConfirmDoc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateConfirmDoc")
   Err.Raise gErrhandler.LastErrNo, "ValidateConfirmDoc", gErrhandler.LastErrMsg
End Function
Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

InsertData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_InsAdjustRent", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function
Private Function ApprAdj() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
   ApprAdj = False
   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_ApprAdjustRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   

   
   ApprAdj = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ApprAdj")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
DeleteData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_DelAdjustRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
Private Function CancelApprAdj() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
   CancelApprAdj = False
   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_CancelApprAdjustRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   

   
   CancelApprAdj = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelApprAdj")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSASc, "E2_UpdAdjustRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

LoadData = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSASc, pSASD, "ADJ_RENT_ID", mAdjRentId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtAdjDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetAdjustRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   mAdjRentId = SASDGetValue(gSASc, rcode, "ADJ_RENT_ID")
   txtAdjDocNo.Text = SASDGetValue(gSASc, rcode, "ADJUST_DOC_NO")
   mOldDocNo = txtAdjDocNo.Text
   mskDate(CD_DOC_DATE).Text = ThaiDate(SASDGetValue(gSASc, rcode, "DOC_DATE"))
   mInstaId = SASDGetValue(gSASc, rcode, "INSTAL_ID")
   txtAdjCause.Text = SASDGetValue(gSASc, rcode, "ADJ_CAUSE")
   mAdjStatus = SASDGetValue(gSASc, rcode, "ADJ_STATUS")
   
   If mAdjStatus = "Y" Or mAdjStatus = "S" Then
      chkAdjY.value = "1"
      chkAdjN.value = "0"
   ElseIf mAdjStatus = "N" Then
      chkAdjY.value = "0"
      chkAdjN.value = "1"
   Else
      chkAdjY.value = "0"
      chkAdjN.value = "0"
   End If
   
   txtRenterName.Text = SASDGetValue(gSASc, rcode, "SIGN_RENTER_NAME")
   txtRenterPos.Text = SASDGetValue(gSASc, rcode, "SIGN_RENTER_POS")
   If SASDGetValue(gSASc, rcode, "SIGN_RENTER_DATE") <> "" Then
      mskDate(CD_RENTER_DATE).Text = ThaiDate(SASDGetValue(gSASc, rcode, "SIGN_RENTER_DATE"))
   Else
      mskDate(CD_RENTER_DATE).Text = gConstMskDate
   End If
   cboLessorName.Text = SASDGetValue(gSASc, rcode, "SIGN_LESSOR_NAME")
   txtLessorPos.Text = SASDGetValue(gSASc, rcode, "SIGN_LESSOR_POS")
   
   If SASDGetValue(gSASc, rcode, "SIGN_LESSOR_DATE") <> "" Then
      mskDate(CD_LESSOR_DATE).Text = ThaiDate(SASDGetValue(gSASc, rcode, "SIGN_LESSOR_DATE"))
   Else
      mskDate(CD_LESSOR_DATE).Text = gConstMskDate
   End If
   txtRentDocNo.Text = SASDGetValue(gSASc, rcode, "RENT_DOC_NO")
   txtInstalNo.Text = SASDGetValue(gSASc, rcode, "INSTAL_NO")
   If SASDGetValue(gSASc, rcode, "SEND_DATE") <> "" Then
      mskDate(CD_SEND_DATE).Text = ThaiDate(SASDGetValue(gSASc, rcode, "SEND_DATE"))
   Else
      mskDate(CD_SEND_DATE).Text = gConstMskDate
   End If
   mRenterType = SASDGetValue(gSASc, rcode, "RENTER_TYPE")
      
  
   Select Case mRenterType
      Case "A": txtRenterType.Text = "กรมทามหลวง"
      Case "B": txtRenterType.Text = "หน่วยงานราชการอื่น"
      Case "C": txtRenterType.Text = "เอกชนนิติบุคคล"
      Case "D": txtRenterType.Text = "บุคคลธรรมดา"
   End Select
   
   txtRenterCode.Text = SASDGetValue(gSASc, rcode, "RENTER_CODE")
   txtRenterDesc.Text = SASDGetValue(gSASc, rcode, "RENTER_NAME")
   txtRenterOrgCode.Text = SASDGetValue(gSASc, rcode, "RENT_ORG_CODE")
   txtRenterOrgName.Text = SASDGetValue(gSASc, rcode, "RENT_ORG_NAME")
  '  = SASDGetValue(gSASc, rcode, "APPR_ORG_NAME")
   txtCreateUser.Text = SASDGetValue(gSASc, rcode, "CREATE_USER")
   txtUpdateUser.Text = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "CREATE_DATETIME"))
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "UPDATE_DATETIME"))
   
LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function GetData() As Boolean
On Error GoTo ErrHandle
   
   If Not LoadData Then
      iMode = Initial
      Call ClearFieldNonHeader
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Sub ClearFieldNonHeader()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.Name <> txtAdjDocNo.Name Then
         obj.Text = ""
      End If
      If (TypeOf obj Is ComboSelect) Then
         obj.TextClear
      End If
    
      If (TypeOf obj Is MaskEdBox) Then
         obj.Text = ClearMskEd(obj)
      End If
      
   Next obj
   
   chkAdjN.value = 0
   chkAdjY.value = 0
   mAdjRentId = ""
   mInstaId = ""
   mRenterType = ""
   mAdjStatus = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldNonHeader", gErrhandler.LastErrMsg
End Sub
Private Sub ClearAllField()
On Error GoTo ErrHandle
   
   Call ClearFieldNonHeader
   txtAdjDocNo.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllField")
   Err.Raise gErrhandler.LastErrNo, "ClearAllField", gErrhandler.LastErrMsg
End Sub





Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set frmEMSS279 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub txtAdjCause_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAdjCause)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAdjCause_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub txtAdjDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   Call ClearFieldNonHeader
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAdjDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtAdjDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAdjDocNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAdjDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtAdjDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   If Trim$(txtAdjDocNo.Text) = "" Then GoTo BEFORE_EXIT
   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   Call GetData
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAdjDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLessorPos_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtLessorPos)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLessorPos_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRentDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mInstaId = "" Then GoTo BEFORE_EXIT
   
   txtRenterCode.Text = ""
   txtRenterDesc.Text = ""
   txtRenterOrgName.Text = ""
   txtRenterOrgCode.Text = ""
   cboLessorName.Text = ""
   txtLessorPos.Text = ""
   txtRenterType.Text = ""
   txtRentDocNo.Text = ""
   mInstaId = ""
   txtInstalNo.Text = ""
   mRenterType = ""
   txtRenterName.Text = ""
   txtRenterPos.Text = ""
   mskDate(CD_SEND_DATE).Text = ClearMskEd(mskDate(CD_SEND_DATE))
   


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenterName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenterName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterPos_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenterPos)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterPos_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function chkStatus() As Boolean
On Error GoTo ErrHandle
   
'
'   adj_status
'O:  ขอแก้ไขค่าเช่า
'C:  ยืนยันการแก้ไขค่าเช่า
'Y:  อนุมัติการแก้ไขค่าเช่า
'N:  ไม่อนุมัติการแก้ไขค่าเช่า
'S:  ตำนวณค่าเช่าใหม่แล้ว
   
   lblStatus.Visible = True
   lblStatus.Caption = ""
   Select Case mAdjStatus
      Case "O":
         cmdConfirm.Enabled = True And (iMode = edit)
         cmdConfirm.Visible = True
         cmdReject.Enabled = False
         cmdReject.Visible = False
         cmdAppr.Enabled = False
         cmdAppr.Visible = True
         cmdCancelAppr.Enabled = False
         cmdCancelAppr.Visible = False
         fraInformation.Visible = False
         lblStatus.Caption = "ขอแก้ไขค่าเช่า"
      Case "C":
         cmdConfirm.Enabled = False
         cmdConfirm.Visible = False
         cmdReject.Enabled = True And (iMode = edit)
         cmdReject.Visible = True
         cmdAppr.Enabled = True And (iMode = Ready) And cBoolTag(cmdAppr.tag)
         cmdAppr.Visible = True And (iMode = Ready)
         cmdCancelAppr.Enabled = False
         cmdCancelAppr.Visible = False
         fraInformation.Visible = True
         lblStatus.Caption = "ยืนยันการแก้ไขค่าเช่า"
      Case "Y":
         cmdConfirm.Enabled = False
         cmdConfirm.Visible = False
         cmdReject.Enabled = False
         cmdReject.Visible = True
         cmdAppr.Enabled = False
         cmdAppr.Visible = False
         cmdCancelAppr.Enabled = True And (iMode = Ready) And cBoolTag(cmdCancelAppr.tag)
         cmdCancelAppr.Visible = True And (iMode = Ready)
         fraInformation.Visible = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         lblStatus.Caption = "อนุมัติการแก้ไขค่าเช่า"
      Case "N":
         cmdConfirm.Enabled = False
         cmdConfirm.Visible = False
         cmdReject.Enabled = False
         cmdReject.Visible = True
         cmdAppr.Enabled = False
         cmdAppr.Visible = False
         cmdCancelAppr.Enabled = True And (iMode = Ready) And cBoolTag(cmdCancelAppr.tag)
         cmdCancelAppr.Visible = True And (iMode = Ready)
         fraInformation.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         lblStatus.Caption = "ไม่อนุมัติการแก้ไขค่าเช่า"
      Case "S":
         cmdConfirm.Enabled = False
         cmdConfirm.Visible = False
         cmdReject.Enabled = False
         cmdReject.Visible = True
         cmdAppr.Enabled = False
         cmdAppr.Visible = False
         cmdCancelAppr.Enabled = False
         cmdCancelAppr.Visible = True
         fraInformation.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         lblStatus.Caption = "คำนวณค่าเช่าใหม่แล้ว"
      Case Else
         cmdConfirm.Enabled = False
         cmdConfirm.Visible = True
         cmdReject.Enabled = False
         cmdReject.Visible = False
         cmdAppr.Enabled = False
         cmdAppr.Visible = False
         cmdCancelAppr.Enabled = False
         cmdCancelAppr.Visible = False
         fraInformation.Visible = False
         lblStatus.Visible = False
   End Select

   If lblStatus.Caption <> "" Then lblStatus.Caption = "สถานะ " & lblStatus.Caption
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function SearchClick() As Boolean
On Error GoTo ErrHandle
SearchClick = False
   Dim frm As frmEMSS281
   Set frm = New frmEMSS281
   
   frm.show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   txtAdjDocNo.Text = frm.ADJ_DOC_NO
SearchClick = True
BEFORE_EXIT:
   Unload frm
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Function
