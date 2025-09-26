VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS102 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7245
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   ScaleHeight     =   7245
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExport 
      Caption         =   "ตัวอย่างไฟล์"
      Height          =   350
      Left            =   8400
      TabIndex        =   258
      Top             =   6740
      Width           =   1155
   End
   Begin VB.CommandButton cmdImg 
      Caption         =   "แสดงภาพถ่าย"
      Height          =   350
      Left            =   6000
      TabIndex        =   242
      Top             =   6740
      Width           =   1155
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "นำเข้าไฟล์"
      Height          =   350
      Left            =   7200
      TabIndex        =   237
      Top             =   6740
      Width           =   1155
   End
   Begin VB.Frame fraSelect 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Height          =   195
      Left            =   30
      TabIndex        =   69
      Top             =   0
      Width           =   11595
      Begin VB.OptionButton opt1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เครื่องจักรกลมีหมายเลขรหัสกรมแล้ว"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   200
         Left            =   6120
         TabIndex        =   62
         Top             =   0
         Value           =   -1  'True
         Width           =   3255
      End
      Begin VB.OptionButton opt2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เครื่องจักรกลที่กำหนดหมายเลขรหัสกรมใหม่"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   200
         Left            =   2250
         TabIndex        =   63
         Top             =   0
         Width           =   4095
      End
   End
   Begin VB.Frame fraDetail 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   0
      TabIndex        =   71
      Top             =   120
      Width           =   11655
      Begin EMS.SmartTextBox txtSave 
         Height          =   315
         Left            =   4750
         TabIndex        =   191
         TabStop         =   0   'False
         Top             =   1200
         Width           =   600
         _ExtentX        =   1058
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.CommandButton cmdCon_no 
         Caption         =   "..."
         Height          =   300
         Left            =   3630
         Style           =   1  'Graphical
         TabIndex        =   176
         TabStop         =   0   'False
         Top             =   480
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2728
         Style           =   1  'Graphical
         TabIndex        =   175
         TabStop         =   0   'False
         Top             =   1560
         Width           =   345
      End
      Begin VB.CommandButton cmdDoh_id 
         Caption         =   "..."
         Height          =   300
         Left            =   4335
         Style           =   1  'Graphical
         TabIndex        =   174
         TabStop         =   0   'False
         Top             =   120
         Width           =   375
      End
      Begin VB.ComboBox cboRent 
         Enabled         =   0   'False
         Height          =   315
         Left            =   4000
         TabIndex        =   3
         Text            =   "cboRent"
         Top             =   840
         Width           =   1510
      End
      Begin VB.CommandButton cmdEng_Make 
         Caption         =   "..."
         Height          =   300
         Left            =   8055
         TabIndex        =   73
         TabStop         =   0   'False
         Top             =   2280
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   8
         Left            =   5595
         Style           =   1  'Graphical
         TabIndex        =   72
         TabStop         =   0   'False
         Top             =   480
         Width           =   375
      End
      Begin EMS.SmartTextBox txtReceiptOrder 
         Height          =   315
         Left            =   2040
         TabIndex        =   173
         TabStop         =   0   'False
         Top             =   840
         Width           =   615
         _ExtentX        =   1085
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
      Begin EMS.SmartTextBox txtLocation_rent 
         Height          =   315
         Left            =   2040
         TabIndex        =   177
         TabStop         =   0   'False
         Top             =   1920
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtLocation_rent_name 
         Height          =   315
         Left            =   2730
         TabIndex        =   178
         TabStop         =   0   'False
         Top             =   1920
         Width           =   3255
         _ExtentX        =   5741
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
      Begin EMS.SmartTextBox txtCon_no 
         Height          =   315
         Left            =   2040
         TabIndex        =   1
         Top             =   480
         Width           =   1530
         _ExtentX        =   2699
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
      Begin EMS.SmartTextBox txtCondition_no 
         Height          =   315
         Left            =   7305
         TabIndex        =   179
         TabStop         =   0   'False
         Top             =   465
         Width           =   510
         _ExtentX        =   900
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
      Begin EMS.SmartTextBox txtCondition_name 
         Height          =   315
         Left            =   7875
         TabIndex        =   180
         TabStop         =   0   'False
         Top             =   465
         Width           =   3555
         _ExtentX        =   6271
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
      Begin EMS.SmartTextBox txtStatus_eng 
         Height          =   315
         Left            =   7605
         TabIndex        =   181
         TabStop         =   0   'False
         Top             =   120
         Width           =   3825
         _ExtentX        =   6747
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
      Begin MSMask.MaskEdBox mskDoh_id 
         Height          =   300
         Left            =   2040
         TabIndex        =   0
         Top             =   120
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtReceiptDate 
         Height          =   315
         Left            =   2040
         TabIndex        =   182
         TabStop         =   0   'False
         Top             =   1200
         Width           =   1335
         _ExtentX        =   2355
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
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Left            =   3090
         TabIndex        =   183
         TabStop         =   0   'False
         Top             =   1560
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
      Begin MSMask.MaskEdBox MskOrg_id 
         Height          =   300
         Left            =   2040
         TabIndex        =   4
         Top             =   1560
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtStatus_code 
         Height          =   315
         Left            =   7305
         TabIndex        =   184
         TabStop         =   0   'False
         Top             =   120
         Width           =   270
         _ExtentX        =   476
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
      Begin EMS.SmartTextBox txtEng_id 
         Height          =   315
         Left            =   7305
         TabIndex        =   185
         TabStop         =   0   'False
         Top             =   840
         Width           =   510
         _ExtentX        =   900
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
      Begin EMS.SmartTextBox txtEng_name 
         Height          =   315
         Left            =   7875
         TabIndex        =   186
         TabStop         =   0   'False
         Top             =   840
         Width           =   3555
         _ExtentX        =   6271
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
      Begin EMS.SmartTextBox txtMake_id 
         Height          =   315
         Left            =   7305
         TabIndex        =   187
         TabStop         =   0   'False
         Top             =   1560
         Width           =   510
         _ExtentX        =   900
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
      Begin EMS.SmartTextBox txtMake_name 
         Height          =   315
         Left            =   7875
         TabIndex        =   188
         TabStop         =   0   'False
         Top             =   1560
         Width           =   3555
         _ExtentX        =   6271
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
      Begin EMS.SmartTextBox txtCap_id 
         Height          =   315
         Left            =   7305
         TabIndex        =   189
         TabStop         =   0   'False
         Top             =   1200
         Width           =   510
         _ExtentX        =   900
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
      Begin EMS.SmartTextBox txtCap_name 
         Height          =   315
         Left            =   7875
         TabIndex        =   190
         TabStop         =   0   'False
         Top             =   1200
         Width           =   3555
         _ExtentX        =   6271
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
      Begin EMS.SmartTextBox txtSaveAll 
         Height          =   315
         Left            =   5380
         TabIndex        =   192
         TabStop         =   0   'False
         Top             =   1200
         Width           =   600
         _ExtentX        =   1058
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtRent_name 
         Height          =   315
         Left            =   2730
         TabIndex        =   193
         TabStop         =   0   'False
         Top             =   2640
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
      Begin EMS.SmartTextBox txtRent_id 
         Height          =   315
         Left            =   2040
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   2640
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtModel_id 
         Height          =   315
         Left            =   7305
         TabIndex        =   194
         TabStop         =   0   'False
         Top             =   1920
         Width           =   510
         _ExtentX        =   900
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
      Begin EMS.SmartTextBox txtModel_name 
         Height          =   315
         Left            =   7875
         TabIndex        =   195
         TabStop         =   0   'False
         Top             =   1920
         Width           =   3555
         _ExtentX        =   6271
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
      Begin EMS.SmartTextBox txtEnMake_id 
         Height          =   315
         Left            =   7305
         TabIndex        =   6
         Top             =   2280
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtEnMake_name 
         Height          =   315
         Left            =   8460
         TabIndex        =   196
         TabStop         =   0   'False
         Top             =   2280
         Width           =   2970
         _ExtentX        =   5239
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
      Begin EMS.SmartTextBox txtModel_Motor 
         Height          =   315
         Left            =   7305
         TabIndex        =   7
         Top             =   2640
         Width           =   4125
         _ExtentX        =   7276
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   8
         Left            =   4560
         TabIndex        =   2
         Top             =   480
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   405
         Left            =   120
         TabIndex        =   216
         Top             =   3000
         Width           =   5955
         _ExtentX        =   10504
         _ExtentY        =   714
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
      Begin EMS.SmartTextBox txtRenterCode 
         Height          =   315
         Left            =   2040
         TabIndex        =   247
         TabStop         =   0   'False
         Top             =   2280
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   2730
         TabIndex        =   248
         TabStop         =   0   'False
         Top             =   2280
         Width           =   3255
         _ExtentX        =   5741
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
      Begin VB.Frame fraMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3195
         Left            =   30
         TabIndex        =   74
         Top             =   3300
         Width           =   11520
         Begin VB.Frame fraUpgrade 
            BackColor       =   &H00E8EFE0&
            Height          =   735
            Left            =   60
            TabIndex        =   140
            Top             =   1980
            Visible         =   0   'False
            Width           =   795
            Begin GridEX20.GridEX grdData 
               Height          =   2580
               Left            =   180
               TabIndex        =   141
               TabStop         =   0   'False
               Top             =   270
               Width           =   11115
               _ExtentX        =   19606
               _ExtentY        =   4551
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               PreviewRowLines =   4
               TabKeyBehavior  =   1
               ColumnAutoResize=   -1  'True
               HeaderStyle     =   2
               MethodHoldFields=   -1  'True
               AllowEdit       =   0   'False
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmEMSS102.frx":0000
               FormatStyle(2)  =   "frmEMSS102.frx":00E0
               FormatStyle(3)  =   "frmEMSS102.frx":023C
               FormatStyle(4)  =   "frmEMSS102.frx":02EC
               FormatStyle(5)  =   "frmEMSS102.frx":03A0
               FormatStyle(6)  =   "frmEMSS102.frx":0478
               FormatStyle(7)  =   "frmEMSS102.frx":0530
               ImageCount      =   0
               PrinterProperties=   "frmEMSS102.frx":0550
            End
         End
         Begin VB.Frame fraRate_Rent 
            BackColor       =   &H00E8EFE0&
            Height          =   855
            Left            =   1260
            TabIndex        =   170
            Top             =   1920
            Visible         =   0   'False
            Width           =   1710
            Begin GridEX20.GridEX GridRent2 
               Height          =   1095
               Left            =   120
               TabIndex        =   58
               TabStop         =   0   'False
               Top             =   360
               Width           =   11110
               _ExtentX        =   19606
               _ExtentY        =   1931
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               PreviewRowLines =   4
               TabKeyBehavior  =   1
               ColumnAutoResize=   -1  'True
               HeaderStyle     =   2
               MethodHoldFields=   -1  'True
               AllowEdit       =   0   'False
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               ColumnsCount    =   4
               Column(1)       =   "frmEMSS102.frx":0728
               Column(2)       =   "frmEMSS102.frx":0868
               Column(3)       =   "frmEMSS102.frx":098C
               Column(4)       =   "frmEMSS102.frx":0AB4
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmEMSS102.frx":0BD0
               FormatStyle(2)  =   "frmEMSS102.frx":0CB0
               FormatStyle(3)  =   "frmEMSS102.frx":0E0C
               FormatStyle(4)  =   "frmEMSS102.frx":0EBC
               FormatStyle(5)  =   "frmEMSS102.frx":0F70
               FormatStyle(6)  =   "frmEMSS102.frx":1048
               FormatStyle(7)  =   "frmEMSS102.frx":1100
               ImageCount      =   0
               PrinterProperties=   "frmEMSS102.frx":1120
            End
            Begin GridEX20.GridEX GridRent 
               Height          =   1185
               Left            =   120
               TabIndex        =   59
               TabStop         =   0   'False
               Top             =   1800
               Width           =   11110
               _ExtentX        =   19606
               _ExtentY        =   2090
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               PreviewRowLines =   4
               TabKeyBehavior  =   1
               ColumnAutoResize=   -1  'True
               HeaderStyle     =   2
               MethodHoldFields=   -1  'True
               AllowEdit       =   0   'False
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               ColumnsCount    =   4
               Column(1)       =   "frmEMSS102.frx":12F8
               Column(2)       =   "frmEMSS102.frx":1438
               Column(3)       =   "frmEMSS102.frx":155C
               Column(4)       =   "frmEMSS102.frx":1684
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmEMSS102.frx":17A0
               FormatStyle(2)  =   "frmEMSS102.frx":1880
               FormatStyle(3)  =   "frmEMSS102.frx":19DC
               FormatStyle(4)  =   "frmEMSS102.frx":1A8C
               FormatStyle(5)  =   "frmEMSS102.frx":1B40
               FormatStyle(6)  =   "frmEMSS102.frx":1C18
               FormatStyle(7)  =   "frmEMSS102.frx":1CD0
               ImageCount      =   0
               PrinterProperties=   "frmEMSS102.frx":1CF0
            End
            Begin VB.Label Label19 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "อัตราค่าเช่านอกกรมทางหลวง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   172
               Top             =   1560
               Width           =   2025
            End
            Begin VB.Label Label20 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "อัตราค่าเช่าของกรมทางหลวง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   171
               Top             =   150
               Width           =   1965
            End
         End
         Begin VB.Frame fraPro_Car 
            BackColor       =   &H00E8EFE0&
            Height          =   1110
            Left            =   10890
            TabIndex        =   88
            Top             =   1680
            Visible         =   0   'False
            Width           =   1815
            Begin EMS.SmartTextBox txtRemark 
               Height          =   405
               Left            =   2280
               TabIndex        =   27
               Top             =   1725
               Width           =   8775
               _ExtentX        =   15478
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   100
               MultiLine       =   -1  'True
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
            Begin EMS.SmartTextBox txtCountry_Produce 
               Height          =   315
               Left            =   4440
               TabIndex        =   89
               TabStop         =   0   'False
               Top             =   555
               Width           =   3150
               _ExtentX        =   5556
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
            Begin EMS.SmartTextBox txtYear_Produce 
               Height          =   315
               Left            =   2280
               TabIndex        =   90
               TabStop         =   0   'False
               Top             =   555
               Width           =   915
               _ExtentX        =   1614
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
            Begin EMS.SmartTextBox txtCar_Detail 
               Height          =   405
               Left            =   2280
               TabIndex        =   91
               TabStop         =   0   'False
               Top             =   1275
               Width           =   8775
               _ExtentX        =   15478
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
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
            Begin EMS.SmartTextBox txtWidth_car 
               Height          =   315
               Index           =   0
               Left            =   8880
               TabIndex        =   92
               TabStop         =   0   'False
               Top             =   195
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               InputStyle      =   3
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
            Begin EMS.SmartTextBox txtWidth_car 
               Height          =   315
               Index           =   1
               Left            =   8880
               TabIndex        =   93
               TabStop         =   0   'False
               Top             =   555
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               InputStyle      =   3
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
            Begin EMS.SmartTextBox txtWidth_total_car 
               Height          =   315
               Left            =   8880
               TabIndex        =   94
               TabStop         =   0   'False
               Top             =   915
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               InputStyle      =   3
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
            Begin EMS.SmartTextBox txtSize 
               Height          =   315
               Index           =   0
               Left            =   2280
               TabIndex        =   95
               TabStop         =   0   'False
               Top             =   195
               Width           =   1065
               _ExtentX        =   1879
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtSize 
               Height          =   315
               Index           =   1
               Left            =   3600
               TabIndex        =   96
               TabStop         =   0   'False
               Top             =   195
               Width           =   1065
               _ExtentX        =   1879
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtSize 
               Height          =   315
               Index           =   2
               Left            =   4920
               TabIndex        =   97
               TabStop         =   0   'False
               Top             =   195
               Width           =   1065
               _ExtentX        =   1879
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtAuditYearRemark 
               Height          =   405
               Left            =   2280
               TabIndex        =   28
               Top             =   2175
               Width           =   8775
               _ExtentX        =   15478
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
            Begin EMS.SmartTextBox txtAuditBetweenRemark 
               Height          =   405
               Left            =   2280
               TabIndex        =   29
               Top             =   2620
               Width           =   8775
               _ExtentX        =   15478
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
            Begin EMS.SmartTextBox txtOld 
               Height          =   315
               Left            =   5760
               TabIndex        =   252
               TabStop         =   0   'False
               Top             =   930
               Width           =   915
               _ExtentX        =   1614
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtOld_Doh 
               Height          =   315
               Left            =   2280
               TabIndex        =   253
               TabStop         =   0   'False
               Top             =   930
               Width           =   915
               _ExtentX        =   1614
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.Label Label85 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "อายุการใช้งานกรมทางหลวง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   330
               TabIndex        =   257
               Top             =   960
               Width           =   1920
            End
            Begin VB.Label Label84 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "อายุการใช้งานกรมบัญชีกลาง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3720
               TabIndex        =   256
               Top             =   960
               Width           =   1995
            End
            Begin VB.Label Label83 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ปี"
               Height          =   255
               Left            =   3360
               TabIndex        =   255
               Top             =   960
               Width           =   195
            End
            Begin VB.Label Label82 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ปี"
               Height          =   255
               Left            =   6840
               TabIndex        =   254
               Top             =   960
               Width           =   195
            End
            Begin VB.Label Label39 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "กิโลกรัม"
               Height          =   195
               Left            =   10440
               TabIndex        =   112
               Top             =   195
               Width           =   570
            End
            Begin VB.Label Label40 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "กิโลกรัม"
               Height          =   195
               Left            =   10440
               TabIndex        =   111
               Top             =   555
               Width           =   570
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "กิโลกรัม"
               Height          =   195
               Left            =   10440
               TabIndex        =   110
               Top             =   915
               Width           =   570
            End
            Begin VB.Label Label42 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "น้ำหนักรวม"
               Height          =   195
               Left            =   8025
               TabIndex        =   109
               Top             =   915
               Width           =   810
            End
            Begin VB.Label Label43 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "น้ำหนักบรรทุก"
               Height          =   195
               Left            =   7815
               TabIndex        =   108
               Top             =   555
               Width           =   1020
            End
            Begin VB.Label Label45 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "น้ำหนักรถ"
               Height          =   195
               Left            =   8115
               TabIndex        =   107
               Top             =   195
               Width           =   720
            End
            Begin VB.Label Label44 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ขนาดตัวเครื่องจักรกล (กxยxส)"
               Height          =   195
               Left            =   165
               TabIndex        =   106
               Top             =   195
               Width           =   2085
            End
            Begin VB.Label Label30 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "X"
               Height          =   195
               Left            =   3390
               TabIndex        =   105
               Top             =   195
               Width           =   135
            End
            Begin VB.Label Label50 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "X"
               Height          =   195
               Left            =   4710
               TabIndex        =   104
               Top             =   195
               Width           =   135
            End
            Begin VB.Label Label37 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ปี ค.ศ.ที่ผลิต"
               Height          =   195
               Left            =   1380
               TabIndex        =   103
               Top             =   555
               Width           =   870
            End
            Begin VB.Label lblcar 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "อุปกรณ์ประจำรถ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1095
               TabIndex        =   102
               Top             =   1275
               Width           =   1155
            End
            Begin VB.Label Label36 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ประเทศที่ผลิต"
               Height          =   195
               Left            =   3450
               TabIndex        =   101
               Top             =   555
               Width           =   975
            End
            Begin VB.Label lblRemark 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเหตุ/ข้อมูลเพิ่มเติม"
               Height          =   195
               Left            =   540
               TabIndex        =   100
               Top             =   1725
               Width           =   1710
            End
            Begin VB.Label Label75 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเหตุ การตรวจสอบครุภัณฑ์ประจำปี"
               Height          =   420
               Left            =   180
               TabIndex        =   99
               Top             =   2160
               Width           =   2070
            End
            Begin VB.Label Label78 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเหตุ การตรวจสอบครุภัณฑ์ระหว่างปี"
               Height          =   420
               Left            =   135
               TabIndex        =   98
               Top             =   2610
               Width           =   2115
            End
         End
         Begin VB.Frame frmTax 
            BackColor       =   &H00E8EFE0&
            ClipControls    =   0   'False
            Height          =   2925
            Left            =   1800
            TabIndex        =   166
            Top             =   150
            Visible         =   0   'False
            Width           =   10965
            Begin VB.CommandButton cmdFileGps 
               Caption         =   "เพิ่ม/แก้ไข ไฟล์หนังสือรับรองการติดตั้ง GPS"
               Height          =   330
               Left            =   7470
               TabIndex        =   43
               Top             =   1020
               Width           =   3240
            End
            Begin VB.CommandButton cmdFileRegister 
               Caption         =   "เพิ่ม/แก้ไข ไฟล์ใบคู่มือจดทะเบียนรถ"
               Height          =   330
               Left            =   7470
               TabIndex        =   42
               Top             =   270
               Width           =   3240
            End
            Begin VB.CommandButton cmdStopDate 
               Enabled         =   0   'False
               Height          =   300
               Left            =   6990
               Style           =   1  'Graphical
               TabIndex        =   41
               TabStop         =   0   'False
               Top             =   2160
               Width           =   315
            End
            Begin VB.CheckBox chkStop 
               BackColor       =   &H00E8EFE0&
               Caption         =   "หยุดใช้เมื่อวันที่"
               Height          =   195
               Left            =   4200
               TabIndex        =   39
               Top             =   2213
               Width           =   1395
            End
            Begin VB.ComboBox cboReason 
               Enabled         =   0   'False
               Height          =   315
               Left            =   2340
               TabIndex        =   37
               Top             =   1770
               Width           =   2925
            End
            Begin VB.CommandButton cmdDate 
               Enabled         =   0   'False
               Height          =   300
               Index           =   5
               Left            =   3630
               Style           =   1  'Graphical
               TabIndex        =   35
               TabStop         =   0   'False
               Top             =   1050
               Width           =   315
            End
            Begin VB.ComboBox cboTax_Date 
               Height          =   315
               Left            =   2340
               TabIndex        =   36
               Top             =   1410
               Width           =   1695
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   1
               Left            =   6570
               Style           =   1  'Graphical
               TabIndex        =   32
               TabStop         =   0   'False
               Top             =   270
               Width           =   315
            End
            Begin VB.ComboBox cboCar_id 
               Height          =   315
               Left            =   2340
               TabIndex        =   33
               Top             =   660
               Width           =   4575
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   1
               Left            =   5280
               TabIndex        =   31
               Top             =   270
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               AllowPrompt     =   -1  'True
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtShowLicenseNum 
               Height          =   315
               Left            =   2340
               TabIndex        =   238
               TabStop         =   0   'False
               Top             =   270
               Width           =   1695
               _ExtentX        =   2990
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   5
               Left            =   2340
               TabIndex        =   34
               Top             =   1050
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDispDate 
               Height          =   300
               Left            =   2340
               TabIndex        =   38
               Top             =   2160
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               AllowPrompt     =   -1  'True
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskStopDate 
               Height          =   300
               Left            =   5700
               TabIndex        =   40
               Top             =   2160
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblGpsFileStatus 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "ไม่มีไฟล์หนังสือรับรองการติดตั้ง GPS"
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
               Left            =   8145
               TabIndex        =   251
               Top             =   1410
               Width           =   2565
            End
            Begin VB.Label lblRegisterFileStatus 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ไม่มีไฟล์ใบคู่มือจดทะเบียนรถ"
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
               Left            =   8610
               TabIndex        =   250
               Top             =   660
               Width           =   2070
            End
            Begin VB.Label Label81 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่จำหน่าย"
               Height          =   195
               Left            =   1275
               TabIndex        =   244
               Top             =   2220
               Width           =   945
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "สาเหตุที่ไม่ต่ออายุภาษีล่าสุด"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   5
               Left            =   345
               TabIndex        =   241
               Top             =   1770
               Width           =   1875
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "วันสิ้นอายุภาษีล่าสุด"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   4
               Left            =   930
               TabIndex        =   240
               Top             =   1050
               Width           =   1350
            End
            Begin VB.Label Label79 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเลขทะเบียน"
               Height          =   195
               Left            =   1050
               TabIndex        =   239
               Top             =   270
               Width           =   1230
            End
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "งวดภาษี"
               Height          =   195
               Left            =   1710
               TabIndex        =   169
               Top             =   1410
               Width           =   570
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "วันจดทะเบียน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4230
               TabIndex        =   168
               Top             =   270
               Width           =   990
            End
            Begin VB.Label Label26 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ประเภทการจดทะเบียน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   675
               TabIndex        =   167
               Top             =   660
               Width           =   1605
            End
         End
         Begin VB.Frame fraAdd_Cus 
            BackColor       =   &H00E8EFE0&
            Height          =   1350
            Left            =   10830
            TabIndex        =   113
            Top             =   90
            Visible         =   0   'False
            Width           =   1755
            Begin EMS.SmartTextBox txtRef_type 
               Height          =   315
               Left            =   8700
               TabIndex        =   114
               TabStop         =   0   'False
               Top             =   240
               Width           =   2445
               _ExtentX        =   4313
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
            Begin EMS.SmartTextBox txtWarrantyEffDate 
               Height          =   315
               Left            =   1800
               TabIndex        =   115
               TabStop         =   0   'False
               Top             =   600
               Width           =   1095
               _ExtentX        =   1931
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
            Begin EMS.SmartTextBox txtVendor_add 
               Height          =   315
               Left            =   4260
               TabIndex        =   116
               TabStop         =   0   'False
               Top             =   2310
               Width           =   6915
               _ExtentX        =   12197
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   0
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
            Begin EMS.SmartTextBox txtVendor_name 
               Height          =   315
               Left            =   1800
               TabIndex        =   117
               TabStop         =   0   'False
               Top             =   2310
               Width           =   2055
               _ExtentX        =   3625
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
            Begin EMS.SmartTextBox txtDealer_add 
               Height          =   315
               Left            =   4260
               TabIndex        =   118
               TabStop         =   0   'False
               Top             =   2670
               Width           =   6915
               _ExtentX        =   12197
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   0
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
            Begin EMS.SmartTextBox txtDealer_name 
               Height          =   315
               Left            =   1800
               TabIndex        =   119
               TabStop         =   0   'False
               Top             =   2670
               Width           =   2055
               _ExtentX        =   3625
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
            Begin EMS.SmartTextBox txtReceipt_no 
               Height          =   315
               Left            =   1800
               TabIndex        =   120
               TabStop         =   0   'False
               Top             =   240
               Width           =   2055
               _ExtentX        =   3625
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
            Begin EMS.SmartTextBox txtTypeMoney 
               Height          =   315
               Left            =   5250
               TabIndex        =   121
               TabStop         =   0   'False
               Top             =   240
               Width           =   2370
               _ExtentX        =   4180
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
            Begin EMS.SmartTextBox txtWarrantyExpDate 
               Height          =   315
               Left            =   4140
               TabIndex        =   122
               TabStop         =   0   'False
               Top             =   600
               Width           =   1095
               _ExtentX        =   1931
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
            Begin EMS.SmartTextBox txtAfterServiceRemark 
               Height          =   465
               Left            =   1800
               TabIndex        =   123
               TabStop         =   0   'False
               Top             =   1290
               Width           =   9375
               _ExtentX        =   16536
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   0
               MaxLength       =   0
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
            Begin EMS.SmartTextBox txtWarrentyRemark 
               Height          =   465
               Left            =   1800
               TabIndex        =   124
               TabStop         =   0   'False
               Top             =   1800
               Width           =   9375
               _ExtentX        =   16536
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   0
               MaxLength       =   0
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
            Begin EMS.SmartTextBox txtLubWarrantyMeter 
               Height          =   315
               Left            =   7650
               TabIndex        =   125
               TabStop         =   0   'False
               Top             =   945
               Width           =   930
               _ExtentX        =   1640
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   7
               MaxValue        =   0
               MaxLength       =   9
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
            Begin EMS.SmartTextBox txtWARRANTY_EFF_DATE 
               Height          =   315
               Left            =   1800
               TabIndex        =   235
               TabStop         =   0   'False
               Top             =   945
               Width           =   1095
               _ExtentX        =   1931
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
            Begin EMS.SmartTextBox txtWARRANTY_EXP_DATE 
               Height          =   315
               Left            =   4140
               TabIndex        =   236
               TabStop         =   0   'False
               Top             =   945
               Width           =   1095
               _ExtentX        =   1931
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
            Begin VB.Label Label29 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ชื่อผู้ขาย/ผู้บริจาค"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   540
               TabIndex        =   139
               Top             =   2310
               Width           =   1215
            End
            Begin VB.Label Label31 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ชื่อตัวแทนจำหน่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   450
               TabIndex        =   138
               Top             =   2670
               Width           =   1305
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ใบเบิกเลขที่"
               Height          =   195
               Index           =   0
               Left            =   915
               TabIndex        =   137
               Top             =   255
               Width           =   840
            End
            Begin VB.Label Label47 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ประเภทเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4350
               TabIndex        =   136
               Top             =   240
               Width           =   825
            End
            Begin VB.Label Label46 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "วิธีการได้มา"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7830
               TabIndex        =   135
               Top             =   240
               Width           =   825
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "วันสิ้นสุดประกัน"
               Height          =   195
               Left            =   2985
               TabIndex        =   134
               Top             =   600
               Width           =   1110
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "วันเริ่มประกัน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   780
               TabIndex        =   133
               Top             =   600
               Width           =   975
            End
            Begin VB.Label Label76 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ที่อยู่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3915
               TabIndex        =   132
               Top             =   2355
               Width           =   300
            End
            Begin VB.Label Label77 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ที่อยู่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3915
               TabIndex        =   131
               Top             =   2670
               Width           =   300
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "บริการหลังการขาย"
               Height          =   195
               Left            =   465
               TabIndex        =   130
               Top             =   1290
               Width           =   1275
            End
            Begin VB.Label Label22 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ประกันความเสียหาย"
               Height          =   195
               Left            =   315
               TabIndex        =   129
               Top             =   1800
               Width           =   1425
            End
            Begin VB.Label Label53 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "มิเตอร์หมดบริการหล่อลื่น"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   5850
               TabIndex        =   128
               Top             =   945
               Width           =   1740
            End
            Begin VB.Label Label49 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ระยะเวลาบริการหล่อลื่น"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   105
               TabIndex        =   127
               Top             =   945
               Width           =   1635
            End
            Begin VB.Label Label74 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3840
               TabIndex        =   126
               Top             =   945
               Width           =   180
            End
         End
         Begin VB.Frame fraMachineDetail 
            BackColor       =   &H00E8EFE0&
            Height          =   1020
            Left            =   3060
            TabIndex        =   75
            Top             =   30
            Visible         =   0   'False
            Width           =   3120
            Begin VB.CheckBox chkOldDoh 
               BackColor       =   &H00E8EFE0&
               Caption         =   "เครื่องยนต์เก่า"
               Height          =   285
               Left            =   9270
               TabIndex        =   24
               Top             =   1620
               Width           =   1785
            End
            Begin VB.ComboBox cboLicenseType 
               Height          =   315
               Left            =   4470
               Style           =   2  'Dropdown List
               TabIndex        =   17
               Top             =   495
               Width           =   1365
            End
            Begin VB.CommandButton cmdDohNoFrom 
               Caption         =   "..."
               Height          =   300
               Left            =   10560
               Style           =   1  'Graphical
               TabIndex        =   233
               TabStop         =   0   'False
               Top             =   1980
               Width           =   330
            End
            Begin EMS.SmartTextBox txtCapacity 
               Height          =   315
               Left            =   1650
               TabIndex        =   14
               Top             =   1980
               Width           =   2955
               _ExtentX        =   5212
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
            Begin VB.ComboBox cboProvince 
               Enabled         =   0   'False
               Height          =   315
               Left            =   8955
               TabIndex        =   19
               Text            =   "cboProvince"
               Top             =   525
               Width           =   2355
            End
            Begin EMS.SmartTextBox txtHorsePower 
               Height          =   315
               Left            =   3570
               TabIndex        =   16
               Top             =   2355
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   999999
               MaxLength       =   0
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
            Begin EMS.SmartTextBox txtCar_Colour 
               Height          =   315
               Left            =   1650
               TabIndex        =   15
               Top             =   2355
               Width           =   1365
               _ExtentX        =   2408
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
            Begin EMS.SmartTextBox txtPosition_motor 
               Height          =   315
               Left            =   7170
               TabIndex        =   26
               Top             =   2355
               Width           =   4095
               _ExtentX        =   7223
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtPosition_car 
               Height          =   315
               Left            =   7170
               TabIndex        =   21
               Top             =   1275
               Width           =   4095
               _ExtentX        =   7223
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtNum_motor 
               Height          =   315
               Left            =   7170
               TabIndex        =   22
               Top             =   1620
               Width           =   1995
               _ExtentX        =   3519
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtPower_id 
               Height          =   315
               Left            =   7155
               TabIndex        =   76
               TabStop         =   0   'False
               Top             =   165
               Width           =   510
               _ExtentX        =   900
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
            Begin EMS.SmartTextBox txtPower_name 
               Height          =   315
               Left            =   7725
               TabIndex        =   77
               TabStop         =   0   'False
               Top             =   165
               Width           =   3555
               _ExtentX        =   6271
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
            Begin EMS.SmartTextBox txtCar_id 
               Height          =   315
               Left            =   7155
               TabIndex        =   18
               Top             =   525
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtNum_car 
               Height          =   315
               Left            =   7170
               TabIndex        =   20
               Top             =   900
               Width           =   4095
               _ExtentX        =   7223
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtNum_motor_first 
               Height          =   315
               Left            =   7170
               TabIndex        =   23
               Top             =   1980
               Width           =   1995
               _ExtentX        =   3519
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtCreateUser 
               Height          =   315
               Left            =   930
               TabIndex        =   217
               TabStop         =   0   'False
               Top             =   2730
               Width           =   1875
               _ExtentX        =   3307
               _ExtentY        =   556
               BackColor       =   14737632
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
               Left            =   3630
               TabIndex        =   218
               TabStop         =   0   'False
               Top             =   2730
               Width           =   1875
               _ExtentX        =   3307
               _ExtentY        =   556
               Alignment       =   2
               BackColor       =   14737632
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
               Left            =   6450
               TabIndex        =   219
               TabStop         =   0   'False
               Top             =   2730
               Width           =   1875
               _ExtentX        =   3307
               _ExtentY        =   556
               BackColor       =   14737632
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
               Left            =   9390
               TabIndex        =   220
               TabStop         =   0   'False
               Top             =   2730
               Width           =   1875
               _ExtentX        =   3307
               _ExtentY        =   556
               Alignment       =   2
               BackColor       =   14737632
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
            Begin MSMask.MaskEdBox mskDohNoFrom 
               Height          =   300
               Left            =   9270
               TabIndex        =   25
               Top             =   1980
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   12
               Mask            =   "##-####-##-#"
               PromptChar      =   "_"
            End
            Begin VB.Frame fraEquipReplace 
               BackColor       =   &H00E8EFE0&
               Height          =   1965
               Left            =   0
               TabIndex        =   227
               Top             =   0
               Width           =   4275
               Begin VB.ComboBox cboTask 
                  Height          =   315
                  Left            =   1650
                  Style           =   2  'Dropdown List
                  TabIndex        =   9
                  Top             =   510
                  Width           =   2385
               End
               Begin VB.CommandButton cmdDoh_no 
                  Caption         =   "..."
                  Height          =   300
                  Left            =   2970
                  Style           =   1  'Graphical
                  TabIndex        =   12
                  TabStop         =   0   'False
                  Top             =   1215
                  Width           =   330
               End
               Begin VB.ComboBox cboSetType 
                  Height          =   315
                  Left            =   1650
                  Style           =   2  'Dropdown List
                  TabIndex        =   8
                  Top             =   150
                  Width           =   2385
               End
               Begin VB.ComboBox cboObtainEquip 
                  Height          =   315
                  Left            =   1650
                  Style           =   2  'Dropdown List
                  TabIndex        =   10
                  Top             =   870
                  Width           =   2385
               End
               Begin EMS.SmartTextBox txtReplDohYear 
                  Height          =   315
                  Left            =   1650
                  TabIndex        =   13
                  Top             =   1560
                  Width           =   885
                  _ExtentX        =   1561
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   1
                  MaxValue        =   9999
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
               Begin MSMask.MaskEdBox mskDohNo 
                  Height          =   300
                  Left            =   1650
                  TabIndex        =   11
                  Top             =   1215
                  Width           =   1275
                  _ExtentX        =   2249
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   12
                  Mask            =   "##-####-##-#"
                  PromptChar      =   "_"
               End
               Begin VB.Label Label71 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ลักษณะงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Index           =   5
                  Left            =   720
                  TabIndex        =   243
                  Top             =   555
                  Width           =   855
               End
               Begin VB.Label Label34 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "หมายเลขถูกทดแทน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   231
                  Top             =   1245
                  Width           =   1470
               End
               Begin VB.Label lblReplDohYear 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ปีงบประมาณที่ทดแทน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   60
                  TabIndex        =   230
                  Top             =   1590
                  Width           =   1440
               End
               Begin VB.Label Label71 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ประเภท"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Index           =   3
                  Left            =   615
                  TabIndex        =   229
                  Top             =   915
                  Width           =   975
               End
               Begin VB.Label Label71 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ชุดเครื่องจักรกล"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Index           =   2
                  Left            =   375
                  TabIndex        =   228
                  Top             =   195
                  Width           =   1185
               End
            End
            Begin VB.Label Label80 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "รูปแบบเลขทะเบียน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   4470
               TabIndex        =   234
               Top             =   210
               Width           =   1365
            End
            Begin VB.Label Label71 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ขนาดสมรรถนะ"
               Height          =   315
               Index           =   4
               Left            =   525
               TabIndex        =   232
               Top             =   2010
               Width           =   1065
            End
            Begin VB.Label Label56 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สร้าง"
               Height          =   345
               Left            =   2910
               TabIndex        =   224
               Top             =   2730
               Width           =   855
            End
            Begin VB.Label Label57 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้สร้าง"
               Height          =   375
               Left            =   390
               TabIndex        =   223
               Top             =   2730
               Width           =   555
            End
            Begin VB.Label Label54 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ปรับปรุง"
               Height          =   375
               Left            =   5730
               TabIndex        =   222
               Top             =   2730
               Width           =   735
            End
            Begin VB.Label Label55 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ปรับปรุง"
               Height          =   375
               Left            =   8430
               TabIndex        =   221
               Top             =   2730
               Width           =   915
            End
            Begin VB.Label Label35 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเลขเครื่องยนต์ที่จดทะเบียน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   4830
               TabIndex        =   87
               Top             =   1620
               Width           =   2295
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเลขตัวรถ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   6090
               TabIndex        =   86
               Top             =   900
               Width           =   1035
            End
            Begin VB.Label Label48 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "จังหวัด"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8460
               TabIndex        =   85
               Top             =   525
               Width           =   465
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเลขทะเบียน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   5895
               TabIndex        =   84
               Top             =   525
               Width           =   1230
            End
            Begin VB.Label Label25 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "รหัสต้นกำลัง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   6270
               TabIndex        =   83
               Top             =   165
               Width           =   855
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเลขเครื่องยนต์ปัจจุบัน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   5205
               TabIndex        =   82
               Top             =   1980
               Width           =   1920
            End
            Begin VB.Label Label71 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "สีเครื่องจักรกล"
               ForeColor       =   &H00FF0000&
               Height          =   315
               Index           =   0
               Left            =   600
               TabIndex        =   81
               Top             =   2385
               Width           =   1005
            End
            Begin VB.Label Label71 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "แรงม้า"
               Height          =   315
               Index           =   1
               Left            =   3060
               TabIndex        =   80
               Top             =   2385
               Width           =   465
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ตำแหน่งหมายเลขเครื่องยนต์"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   5115
               TabIndex        =   79
               Top             =   2355
               Width           =   2010
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ตำแหน่งหมายเลขตัวรถ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   5490
               TabIndex        =   78
               Top             =   1275
               Width           =   1635
            End
         End
         Begin VB.Frame frmInsurancePolicy 
            BackColor       =   &H00E8EFE0&
            Height          =   1275
            Left            =   30
            TabIndex        =   142
            Top             =   300
            Visible         =   0   'False
            Width           =   1575
            Begin VB.Frame Frame2 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ภาคบังคับ"
               Height          =   1350
               Left            =   90
               TabIndex        =   143
               Top             =   120
               Width           =   11055
               Begin VB.CommandButton cmdPrintPolicy 
                  Caption         =   "พิมพ์รายละเอียดเครื่องจักรกล"
                  Height          =   300
                  Left            =   1770
                  TabIndex        =   245
                  Top             =   960
                  Width           =   2415
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   0
                  Left            =   8085
                  Style           =   1  'Graphical
                  TabIndex        =   147
                  TabStop         =   0   'False
                  Top             =   240
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   2
                  Left            =   10470
                  Style           =   1  'Graphical
                  TabIndex        =   146
                  TabStop         =   0   'False
                  Top             =   240
                  Width           =   375
               End
               Begin VB.ComboBox cboInsurLawType 
                  Height          =   315
                  Left            =   1770
                  TabIndex        =   46
                  Top             =   593
                  Width           =   2415
               End
               Begin VB.CommandButton cmdInsurLawCop 
                  Caption         =   "..."
                  Height          =   300
                  Left            =   10500
                  Style           =   1  'Graphical
                  TabIndex        =   145
                  TabStop         =   0   'False
                  Top             =   600
                  Width           =   345
               End
               Begin VB.CommandButton cmdInsurLaw 
                  Caption         =   "รายละเอียดไฟล์กรมธรรม์"
                  Height          =   330
                  Left            =   8760
                  TabIndex        =   144
                  Top             =   960
                  Width           =   2070
               End
               Begin EMS.SmartTextBox txtInsurLawNo 
                  Height          =   315
                  Left            =   1770
                  TabIndex        =   30
                  Top             =   240
                  Width           =   1935
                  _ExtentX        =   3413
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   0
                  Left            =   6960
                  TabIndex        =   44
                  Top             =   240
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   2
                  Left            =   9330
                  TabIndex        =   45
                  Top             =   240
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtInsurLawPrice 
                  Height          =   315
                  Left            =   4635
                  TabIndex        =   47
                  Top             =   600
                  Width           =   1020
                  _ExtentX        =   1799
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   2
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
               Begin EMS.SmartTextBox txtInsurLawCop 
                  Height          =   315
                  Left            =   6960
                  TabIndex        =   48
                  TabStop         =   0   'False
                  Top             =   600
                  Width           =   3465
                  _ExtentX        =   6112
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin VB.Label lblInsurLawFileStatus 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ไม่มีไฟล์กรมธรรม์"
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
                  Left            =   7335
                  MousePointer    =   99  'Custom
                  TabIndex        =   225
                  Top             =   1020
                  Width           =   1275
               End
               Begin VB.Label Label58 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "กรมธรรม์เลขที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   690
                  TabIndex        =   153
                  Top             =   293
                  Width           =   1035
               End
               Begin VB.Label Label59 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ระยะเวลาคุ้มครอง วันที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   5310
                  TabIndex        =   152
                  Top             =   300
                  Width           =   1605
               End
               Begin VB.Label Label60 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   9120
                  TabIndex        =   151
                  Top             =   293
                  Width           =   180
               End
               Begin VB.Label Label64 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ประเภทรถ/ขนาด/ที่นั่ง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   135
                  TabIndex        =   150
                  Top             =   653
                  Width           =   1590
               End
               Begin VB.Label Label65 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ราคา"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   4230
                  TabIndex        =   149
                  Top             =   653
                  Width           =   345
               End
               Begin VB.Label Label66 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "บริษัทประกันภัย"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   5760
                  TabIndex        =   148
                  Top             =   660
                  Width           =   1125
               End
            End
            Begin VB.Frame Frame3 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ภาคสมัครใจ"
               Height          =   1350
               Left            =   90
               TabIndex        =   154
               Top             =   1560
               Width           =   11055
               Begin VB.OptionButton optInsurCls4 
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "3 พลัส"
                  Height          =   240
                  Left            =   3200
                  TabIndex        =   249
                  Top             =   615
                  Width           =   735
               End
               Begin VB.CommandButton cmdInsurCls 
                  Caption         =   "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
                  Height          =   330
                  Left            =   8775
                  TabIndex        =   158
                  Top             =   960
                  Width           =   2070
               End
               Begin VB.CommandButton cmdInsurClsCop 
                  Caption         =   "..."
                  Height          =   300
                  Left            =   10500
                  Style           =   1  'Graphical
                  TabIndex        =   157
                  TabStop         =   0   'False
                  Top             =   600
                  Width           =   345
               End
               Begin VB.ComboBox cboInsurClsType 
                  Height          =   315
                  Left            =   1770
                  TabIndex        =   55
                  Top             =   960
                  Width           =   2415
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   4
                  Left            =   10470
                  Style           =   1  'Graphical
                  TabIndex        =   156
                  TabStop         =   0   'False
                  Top             =   240
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   3
                  Left            =   8085
                  Style           =   1  'Graphical
                  TabIndex        =   155
                  TabStop         =   0   'False
                  Top             =   240
                  Width           =   375
               End
               Begin VB.OptionButton optInsurCls1 
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "1"
                  Height          =   240
                  Left            =   1770
                  TabIndex        =   50
                  Top             =   615
                  Value           =   -1  'True
                  Width           =   375
               End
               Begin VB.OptionButton optInsurCls2 
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "2"
                  Height          =   240
                  Left            =   2235
                  TabIndex        =   51
                  Top             =   615
                  Width           =   375
               End
               Begin VB.OptionButton optInsurCls3 
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "3"
                  Height          =   240
                  Left            =   2720
                  TabIndex        =   52
                  Top             =   615
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtInsurClsNo 
                  Height          =   315
                  Left            =   1770
                  TabIndex        =   49
                  Top             =   225
                  Width           =   1935
                  _ExtentX        =   3413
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   3
                  Left            =   6960
                  TabIndex        =   53
                  Top             =   240
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   4
                  Left            =   9330
                  TabIndex        =   54
                  Top             =   240
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtInsurClsPrice 
                  Height          =   315
                  Left            =   4635
                  TabIndex        =   56
                  Top             =   960
                  Width           =   1020
                  _ExtentX        =   1799
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   2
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
               Begin EMS.SmartTextBox txtInsurClsCop 
                  Height          =   315
                  Left            =   6960
                  TabIndex        =   57
                  TabStop         =   0   'False
                  Top             =   600
                  Width           =   3465
                  _ExtentX        =   6112
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin VB.Label lblInsurClsFileStatus 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ไม่มีไฟล์กรมธรรม์"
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
                  Left            =   7335
                  TabIndex        =   226
                  Top             =   1020
                  Width           =   1275
               End
               Begin VB.Label Label61 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "บริษัทประกันภัย"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   5775
                  TabIndex        =   165
                  Top             =   600
                  Width           =   1125
               End
               Begin VB.Label Label62 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ราคา"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   4215
                  TabIndex        =   164
                  Top             =   990
                  Width           =   345
               End
               Begin VB.Label Label63 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ประเภทรถ/ขนาด/ที่นั่ง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   135
                  TabIndex        =   163
                  Top             =   990
                  Width           =   1590
               End
               Begin VB.Label Label67 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   9120
                  TabIndex        =   162
                  Top             =   240
                  Width           =   180
               End
               Begin VB.Label Label68 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "ระยะเวลาคุ้มครอง วันที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   5295
                  TabIndex        =   161
                  Top             =   240
                  Width           =   1605
               End
               Begin VB.Label Label69 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "กรมธรรม์เลขที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   690
                  TabIndex        =   160
                  Top             =   225
                  Width           =   1035
               End
               Begin VB.Label Label70 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00F1E0CD&
                  Caption         =   "ชั้น"
                  ForeColor       =   &H00000000&
                  Height          =   255
                  Left            =   2760
                  TabIndex        =   159
                  Top             =   225
                  Width           =   270
               End
            End
         End
      End
      Begin VB.Label lblRenter 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1600
         TabIndex        =   246
         Top             =   2280
         Width           =   360
      End
      Begin VB.Label Label51 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกแล้ว"
         Height          =   195
         Left            =   3420
         TabIndex        =   203
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รุ่นเครื่องจักรกล"
         Height          =   195
         Left            =   6150
         TabIndex        =   215
         Top             =   1920
         Width           =   1125
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สัญญาเลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1185
         TabIndex        =   214
         Top             =   480
         Width           =   795
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขรหัสกรม"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   750
         TabIndex        =   213
         Top             =   120
         Width           =   1230
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   212
         Top             =   1560
         Width           =   1860
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลผู้ให้เช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   165
         TabIndex        =   211
         Top             =   1920
         Width           =   1815
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสสภาพ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6600
         TabIndex        =   210
         Top             =   480
         Width           =   675
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5895
         TabIndex        =   209
         Top             =   120
         Width           =   1380
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่คณะกรรมการตรวจรับ"
         Height          =   195
         Left            =   120
         TabIndex        =   208
         Top             =   1200
         Width           =   1860
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยี่ห้อเครื่องจักรกล"
         Height          =   195
         Left            =   6060
         TabIndex        =   207
         Top             =   1560
         Width           =   1215
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   6075
         TabIndex        =   206
         Top             =   840
         Width           =   1200
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสสมรรถนะ"
         Height          =   195
         Left            =   6315
         TabIndex        =   205
         Top             =   1200
         Width           =   960
      End
      Begin VB.Label Label52 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "/ทั้งหมด"
         Height          =   195
         Left            =   4170
         TabIndex        =   204
         Top             =   1200
         Width           =   570
      End
      Begin VB.Label Label73 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "การคิดค่าเช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3080
         TabIndex        =   202
         Top             =   840
         Width           =   915
      End
      Begin VB.Label Label72 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   765
         TabIndex        =   201
         Top             =   2640
         Width           =   1215
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่ตรวจรับ"
         Height          =   195
         Left            =   1035
         TabIndex        =   200
         Top             =   840
         Width           =   945
      End
      Begin VB.Label Label28 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยี่ห้อเครื่องยนต์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6150
         TabIndex        =   199
         Top             =   2280
         Width           =   1065
      End
      Begin VB.Label Label33 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รุ่นเครื่องยนต์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6240
         TabIndex        =   198
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label Label38 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4050
         TabIndex        =   197
         Top             =   480
         Width           =   480
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   350
      Left            =   10500
      TabIndex        =   61
      Top             =   6740
      Width           =   1155
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   350
      Left            =   10500
      TabIndex        =   70
      Top             =   6740
      Width           =   1155
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   350
      Left            =   4800
      TabIndex        =   68
      Top             =   6740
      Width           =   1155
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   350
      Left            =   5
      TabIndex        =   64
      Top             =   6740
      Width           =   1155
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   350
      Left            =   1200
      TabIndex        =   65
      Top             =   6740
      Width           =   1155
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   350
      Left            =   2400
      TabIndex        =   66
      Top             =   6740
      Width           =   1155
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   350
      Left            =   9270
      TabIndex        =   60
      Top             =   6740
      Width           =   1155
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   350
      Left            =   3600
      TabIndex        =   67
      Top             =   6740
      Width           =   1155
   End
   Begin MSComDlg.CommonDialog exportToPdf 
      Left            =   8370
      Top             =   6720
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmEMSS102"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS102"
Private Const SCREEN_ID As String = "EMSS102"
Private Const TITLE_NAME As String = "การลงทะเบียนเครื่องจักรกล"
Private Const FilterPic = "PDF (*.pdf)|*.pdf"

Private mSCREEN_NO As String

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mGridEX2 As CGridEX
Private mArray2 As CgrdArray
Private mGridEX3 As CGridEX
Private mArray3 As CgrdArray
Private mcgrdArrayPrint() As String
Private Const CONST_COL_NAME As String = "COL_COLOR"
Private Const mCONST_LICENSE_DATE As Long = 1

Private Const CONST_GRID_EQ_CON_NO = 0
Private Const CONST_GRID_RECEIPT_DATE = 1
Private Const CONST_GRID_EQ_TYPE_NAME = 2
Private Const CONST_GRID_MAKE_NAME = 3
Private Const CONST_GRID_MODEL_NAME = 4
Private Const CONST_GRID_QUANTITY = 5
Private Const CONST_GRID_EQ_CON_ID = 6
Private Const CONST_GRID_COL_COUNT = 7

Private Const CONST_INSUR_CODE = 0
Private Const CONST_INSUR_NAME = 1
Private Const CONST_INSUR_PRICE = 2
Private Const CONST_INSUR_PRICE_1 = 2
Private Const CONST_INSUR_PRICE_2 = 3
Private Const CONST_INSUR_PRICE_3 = 4
Private Const CONST_INSUR_PRICE_3_PLUS = 5
Private Const CONST_TASK_CODE = 0
Private Const CONST_TASK_NAME = 1

Private Const CONST_COL_COUNT = 26
Private Const CONST_RENT_TYPE_NAME = 0 'ประเภทค่าเช่า
Private Const CONST_RATE_DOC_NO = 1 'ชื่อบัญชี
Private Const CONST_RATE_TYPE_NAME = 2 'ประเภทบัญชีอัตราค่าเช่า
Private Const CONST_MONTH_RATE_STEP = 3
Private Const CONST_RATE_CURR_STEP_NO = 4
Private Const CONST_RATE_CURR_AMT = 5
Private Const CONST_RATE01_AMT = 6 ' อัตราค่าเช่า 0.1 เท่า
Private Const CONST_RATE02_AMT = 7 ' อัตราค่าเช่า 0.2 เท่า
Private Const CONST_RATE03_AMT = 8 ' อัตราค่าเช่า 0.3 เท่า
Private Const CONST_RATE04_AMT = 9 ' อัตราค่าเช่า 0.4 เท่า
Private Const CONST_RATE05_AMT = 10 ' อัตราค่าเช่า 0.5 เท่า
Private Const CONST_RATE06_AMT = 11 ' อัตราค่าเช่า 0.6 เท่า
Private Const CONST_RATE07_AMT = 12 ' อัตราค่าเช่า 0.7 เท่า
Private Const CONST_RATE08_AMT = 13 ' อัตราค่าเช่า 0.8 เท่า
Private Const CONST_RATE09_AMT = 14 ' อัตราค่าเช่า 0.9 เท่า
Private Const CONST_RATE10_AMT = 15 ' อัตราค่าเช่า 1.0 เท่า
Private Const CONST_RATE11_AMT = 16 ' อัตราค่าเช่า 1.1 เท่า
Private Const CONST_RATE12_AMT = 17 ' อัตราค่าเช่า 1.2 เท่า
Private Const CONST_RATE13_AMT = 18 ' อัตราค่าเช่า 1.3 เท่า
Private Const CONST_RATE14_AMT = 19 ' อัตราค่าเช่า 1.4 เท่า
Private Const CONST_RATE15_AMT = 20 ' อัตราค่าเช่า 1.5 เท่า
Private Const CONST_RATE16_AMT = 21 ' อัตราค่าเช่า 1.6 เท่า
Private Const CONST_RATE17_AMT = 22 ' อัตราค่าเช่า 1.7 เท่า
Private Const CONST_RATE18_AMT = 23 ' อัตราค่าเช่า 1.8 เท่า
Private Const CONST_RATE19_AMT = 24 ' อัตราค่าเช่า 1.9 เท่า
Private Const CONST_RATE20_AMT = 25 ' อัตราค่าเช่า 2.0 เท่า

Private Const CONST_OVERHAUL_COL_COUNT = 4
Private Const CONST_OVERHAUL_SEQ_NO = 0
Private Const CONST_OVERHAUL_USEABLE_DATE = 1
Private Const CONST_OVERHAUL_COST = 2
Private Const CONST_OVERHAUL_INCRESS_AGE = 3

Private Const CD_DOC_DATE = 8
Private Const CD_INSUR_LAW_EFF_DATE = 0
Private Const CD_INSUR_LAW_EXP_DATE = 2
Private Const CD_INSUR_CLS_EFF_DATE = 3
Private Const CD_INSUR_CLS_EXP_DATE = 4
Private Const CD_LICENSE_DATE = 1
Private Const CD_REG_EXP_DATE = 5

Private Const CBO_OBTAIN_I = "เพิ่มเติม (เครื่องจักรเพิ่มเติม)"
Private Const CBO_OBTAIN_U = "ทดแทน (เครื่องจักรทดแทน)"
Private Const CBO_OBTAIN_BLANK = ""
      
Private Const OPT_CLS_TYPE_1 = "1"
Private Const OPT_CLS_TYPE_2 = "2"
Private Const OPT_CLS_TYPE_3 = "3"
Private Const OPT_CLS_TYPE_3_PLUS = "4"

Private Enum COL_IMPORT_HEADER
   HEADER_BOOKMARK
   FILE_BUDGET_EQUIP_TYPE
   EQ_CON_NO
   RECEIPT_ORDER
   EQ_TYPE_CODE
   IMPORT_OPTION
   count
End Enum

Private Enum COL_IMPORT_DETAIL
   DETAIL_BOOKMARK
   DOH_NO
'   RENT_GROUP_CODE
   RENT_COND_CODE
   OWNER_ORG_CODE
   REG_TYPE_CODE
   License_Num
   LICENSE_PRV_NAME
   LICENSE_DATE
   Reg_Exp_Date
   TAX_MONTH
   CHASSIS_NUM
   CHASSIS_POS
   ENGINE_NUM
   ENGINE_POS
   Remark
   EQ_SET_TYPE_CODE
   FLAG_OBTAIN_EQUIP
   REPL_DOH_NO
   REPL_DOH_YEAR
   TASK_CODE
   USER_NAME
   LICENSE_TYPE
   count
End Enum

Private Enum COL_IMPORT_REPL
   C_DOH_NO
   C_REPL_DOH_NO
   C_REPL_YEAR
   C_EQ_SET_TYPE_CODE
   C_EQ_TASK_CODE
   C_COUNT
End Enum

Private Type EquipConType
   conId As String
   conNo As String
   partReqNo As String
   partReqDate As String
   receiptDate As String
   budgetEqType As String
   eqMoneyTypeCode As String
   eqMoneyTypeName As String
   refTypeCode As String
   ecoLifeMof As String
   ecoLifeDoh As String
   ecoLifeIn As String
   taxmonth As String
   licenseDate As String
   warrantyEffDate As String
   warrantyExpDate As String
   warrantyMeter As String
   pcCountry As String
   EQTypeCode As String
   eqTypeName As String
   eqMakeCode As String
   eqMakeName As String
   eqCapCode As String
   eqCapName As String
   enTypeCode  As String
   enTypeName As String
   eqModelCode As String
   eqModelName  As String
   enMakeCode As String
   enMakeName As String
   enModel As String
   quanity As String
   recQTY  As String
   COST As String
   MFGYear As String
   accessory As String
   supDonName  As String
   supDonAddr As String
   dealerName As String
   dealerAddr As String
   dimWidth As String
   dimLength As String
   dimHeight As String
   weight As String
   playLoad As String
   grossWT As String
   imageId As String
   imageType As String
   CreateUser As String
   createDateTime As String
   UpdateUser As String
   updateDateTime As String
   moneyTypeName  As String
   refTypeName As String
   docDate As String
   receiptOrder As String
   warrantyRemark As String
   horsePower As String
   lubWarrantyEffDate As String
   lubWarrantyExpDate As String
   lubWarrantyMeter As String
   afterServiceRemark As String
   color As String
   EQGroupCode As String
   EQGroupName As String
   
End Type
Private Type myData_
   DOHID As String
   BudgetEquipType As String
   DohNo As String
   eqDohNo As String
   eqConId As String
   eqConNo As String
   receiptOrder As String
   receiptDate As String
   docDate As String
   recQTY As String
   Quantity As String
   ownerOrgId As String
   ownerOrgCode As String
   ownerOrgName As String
   RentOrgId As String
   rentOrgCode As String
   rentOrgName As String
   RentGroupCode As String
   RentGroupName As String
   rentCondCode As String
   rentCondName As String
   eqStatus As String
   eqStatusName As String
   flagTransEquip As String
   eqIndId As String
   eqIndAbbr As String
   EQTypeCode As String
   eqTypeName As String
   eqCapCode As String
   eqCapName As String
   eqMakeCode As String
   eqMakeName As String
   eqModelCode As String
   eqModelName As String
   prvCode As String
   regTypeId As String
   regTypeCode As String
   regTypeName As String
   LicenseNum As String
   licenseProvinceId As String
   ChassisNum As String
   chassisPos As String
   EngineNum As String
   enginePos As String
   imageId As String
   imageType As String
   dimWidth As String
   dimLength As String
   dimHeight As String
   weight As String
   playLoad As String
   grossWT  As String
   MFGYear As String
   pcCountry As String
   accessory As String
   partRequestNo As String
   eqMoneyTypeCode As String
   eqMoneyTypeName As String
   refTypeCode As String
   refTypeName As String
   engineCurNum As String
   UserName As String
   orgId As String
   orgCenter As String
   Remark As String
   taxmonth As String
   licenseDate As String
   enMakeCode As String
   enMakeName As String
   ecoLifeMof As String
   COST As String
   checkCode As String
   disposalDate As String
   createDate As String
   CreateUser As String
   UpdateUser As String
   UpdateDate As String
   eqSetTypeName As String
   enTypeCode As String
   enTypeName As String
   PrvName As String
   enModel  As String
   horsePower  As String
   color As String
   flagObtainEquip  As String
   replDohNo  As String
   replDohId  As String
   replDohYear  As String
   eqSetTypeCode As String
   auditYearRemark  As String
   auditBetweenRemark As String
   regStatus  As String
   regExpDate As String
   regReasonCode As String
   regReasonName As String
   insurLawNo  As String
   insurLawEffDate  As String
   insurLawExpDate As String
   insurLawPriceCode As String
   insurLawPrice  As String
   insurLawPriceName  As String
   insurLawCopCode  As String
   insurLawCopName  As String
   insurLawFileId As String
   insurClsNo  As String
   insurClsEffDate As String
   insurClsExpDate  As String
   insurClsPriceCode As String
   insurClsPriceName As String
   insurClsPrice  As String
   insurClsCopCode  As String
   insurClsCopName  As String
   insurClsFileId  As String
   insurClsType As String
   warrantyEffDate As String
   warrantyExpDate As String
   lubWarrantyEffDate As String
   lubWarrantyExpDate As String
   lubWarrantyMeter As String
   afterServiceRemark As String
   warrantyRemark As String
   supDonName As String
   supDonAddr As String
   dealerName As String
   dealerAddr As String
   DohNoFrom  As String
   DohIdFrom  As String
   capacity As String
   licenseType As String
   OLD_DOH_NO_FULL As String
   taskCode As String
   taskName As String
   stopUseDate As String
   renterId As String
   renterCode As String
   renterName As String
   registerFileId As String
   ecoLifeDoh As String
   GpsFileID As String
   ecoLifeIn As String
End Type

Private Type GridOverhaulType
   Overhaul As String
   usableDate As String
   overhaulCost As String
   increaseAge As String
End Type
Private currDate As String
Private iMode As Enum_ScrMode
Private BUDGET_EQUIP_TYPE As String
Private Org_ID As String
Private org_center As String
Private mConId As String

Private mCheckFromLoad As Boolean
Private msDoh_id As String 'รหัสกรม
Private msNum_id As String 'เลขที่สัญญา
Private msForm As String 'เลขที่ form
Public gsButton As String    'เกิดจากการกด เพิ่ม ลบ แก้ไข

Private mINSUR_LAW_COP_CODE As String
Private mINSUR_CLS_COP_CODE As String

Private mEQ_CON_ID As String
Private mREG_TYPE_ID As String
Private mREG_TYPE_NAME As String
Private mORG_ID As String
Private mDoh_ID As String
Private mENGINE_NUM As String
Private mLICENSE_PRV_ID As String
Private mPRV_NAME As String
Private mReplDohId As String
Private mFromDohId As String
Private mCheckMskDoh As String
Private mCheckProvince_Old As String
Private mTask() As String
Private mProvince() As String
Private mCar_id() As String
Private mCboRent() As String
Private mCboSetType() As String
Private mCboReason() As String
Private mCboInsurLawType() As String
Private mCboInsurClsType() As String

Private mInsurLawFileId As String
Private mOldInsurLawFileId As String

Private mInsurClsFileId As String
Private mOldInsurClsFileId As String

Private mRegisterFileId As String
Private mOldRegisterFileId As String

Private mGpsFileId As String
Private mOldGpsFileId As String

Private mInsurLawFileName As String
Private mInsurClsFileName As String
Private mRegisterFileName As String
Private mGpsFileName As String

Private mInsurLawFilePath As String
Private mInsurClsFilePath As String
Private mRegisterFilePath As String
Private mGpsFilePath As String

Private mInsurLawFilemode As Enum_FileMode
Private mInsurClsFilemode As Enum_FileMode
Private mRegisterFilemode As Enum_FileMode
Private mGpsFilemode As Enum_FileMode

Private Const mConstMachineFormat13 = "__-_____-____-__"
Private Const mConstMachineFormat14 = "__-_____-____-__-_"
Private Const mConstMachineMask13 = "##-#####-####-##"
Private Const mConstMachineMask14 = "##-#####-####-##-#"

Private mRENT_GROUP_CODE As String
Private mRENT_GROUP_NAME As String
Private mRENT_COND_CODE As String
Private mRENT_COND_NAME As String

Private mMAKE_CODE As String

Private bFromLoad As Boolean
Private mIMAGE_ID As String
Private mIMAGE_TYPE As String
Private mIMAGE_ID_OLD As String
Private mIMAGE_POSITION As String
Private EQ_INDEX As Long
Private EQ_COUNT As Long
Private EQUIP As myData_
Private mFileBudgetEquipType As String
Private mImpOption As String
Private Overhaul() As GridOverhaulType
Private equipCon() As EquipConType
Private bHaveCon As Boolean

Private Sub cboCar_id_Change()
   On Error GoTo ErrHandle

   Call CheckRegGroup

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCar_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCar_id_Click()
   On Error GoTo ErrHandle

   Call CheckRegGroup

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCar_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboInsurClsType_Click()
   On Error GoTo ErrHandle

   Dim Index As Long
   
   If (cboInsurClsType.listindex < 0) Or (cboInsurClsType.listindex > UBound(mCboInsurClsType)) Then
      GoTo BEFORE_EXIT
   End If
   
   If optInsurCls1.value Then
      Index = CONST_INSUR_PRICE_1
   ElseIf optInsurCls2.value Then
      Index = CONST_INSUR_PRICE_2
   ElseIf optInsurCls3.value Then
      Index = CONST_INSUR_PRICE_3
   ElseIf optInsurCls4.value Then
      Index = CONST_INSUR_PRICE_3_PLUS
   End If
   
   Call optClsClick(Index)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboInsurClsType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboInsurLawType_Click()
   On Error GoTo ErrHandle

   If (cboInsurLawType.listindex < 0) Or (cboInsurLawType.listindex > UBound(mCboInsurLawType)) Then
      GoTo BEFORE_EXIT
   End If
   
   txtInsurLawPrice.Text = mCboInsurLawType(cboInsurLawType.listindex, CONST_INSUR_PRICE)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboInsurLawType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboObtainEquip_Change()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If cboObtainEquip.Text = CBO_OBTAIN_U Then
      mskDohNo.enabled = True
      cmdDoh_no.enabled = True
      txtReplDohYear.enabled = True
      txtReplDohYear.Locked = False
   Else
      mReplDohId = ""
      txtReplDohYear.Text = ""
      mskDohNo.Text = ClearMskEd(mskDohNo)
      mskDohNo.enabled = False
      cmdDoh_no.enabled = False
      txtReplDohYear.Locked = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboObtainEquip_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboObtainEquip_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If cboObtainEquip.Text = CBO_OBTAIN_U Then
      mskDohNo.enabled = True
      cmdDoh_no.enabled = True
      txtReplDohYear.enabled = True
      txtReplDohYear.Locked = False
   Else
      mReplDohId = ""
      txtReplDohYear.Text = ""
      mskDohNo.Text = ClearMskEd(mskDohNo)
      mskDohNo.enabled = False
      cmdDoh_no.enabled = False
      txtReplDohYear.Locked = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboObtainEquip_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRent_Change()
   On Error GoTo ErrHandle

   cboRent.listindex = -1
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRent_KeyUp(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle

   Call FindDataInComBo(Trim$(cboRent.Text))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRent_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkOldDoh_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If val(chkOldDoh.value) = 0 Then
      mskDohNoFrom.Text = ClearMskEd(mskDohNoFrom)
      mskDohNoFrom.enabled = False
      cmdDohNoFrom.enabled = False
   Else
      mskDohNoFrom.enabled = True
      cmdDohNoFrom.enabled = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkOldDoh_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkStop_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   If chkStop.value = 1 Then
      mskStopDate.enabled = True
      cmdStopDate.enabled = True
   Else
      mskStopDate.enabled = False
      cmdStopDate.enabled = False
      mskStopDate.Text = gConstMskDate
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkStop_Click")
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

Private Sub cmdDoh_no_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS128
   msForm = SCREEN_ID
   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      mskDohNo.Text = frm.DOH_NO
      Call GetDOH(mskDohNo.Text, BUDGET_EQUIP_TYPE, mReplDohId)
      If mDoh_ID = mReplDohId Then
         Call MsgBox("หมายเลขถูกทดแทนซ้ำกับหมายเลขเครื่องจักรกลปัจจุบัน โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDohNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDOH_NO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDohNoFrom_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS128
   msForm = SCREEN_ID
   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      mskDohNoFrom.Text = frm.DOH_NO
   End If
   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohNoFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEng_Make_Click()
   On Error GoTo ErrHandle

   Dim frm As frmEMSS130
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS130
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtEnMake_id.Text = frm.gBrandId
      txtEnMake_name.Text = frm.gBrandName
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_Make_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExport_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim FileName As String
   Dim path As String
   Dim dlgExport As New frmEMSS102_exp
   Load dlgExport
   dlgExport.Show vbModal
      
   If dlgExport.GET_DLG_RESULT <> vbOK Then GoTo BEFORE_EXIT
   
'   FileName = SelectFileImport(path)
'   If FileName = "" Then GoTo BEFORE_EXIT
'
'   If dlgImport.GET_IMPORT_TYPE = 1 Then
'      If Not ImportFile(FileName) Then GoTo BEFORE_EXIT
'   ElseIf dlgImport.GET_IMPORT_TYPE = 2 Then
'      If Not ImportFileRepl(FileName) Then GoTo BEFORE_EXIT
'   End If
'
'   If MyMskDoh_idEnter Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Set dlgExport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set dlgExport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFileGPS_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As New frmEMSS194
   frm.ImpFileDataType = fGps
   
   If mGpsFilemode = fAdd Or mGpsFilemode = fEdit Or mGpsFilemode = fDelete Then
      frm.FileID = mGpsFileId
   Else
      frm.FileID = EQUIP.GpsFileID
   End If
   
   If mGpsFileName <> "" Then
      frm.FileName = mGpsFileName
   ElseIf Trim$(txtShowLicenseNum.Text) = "" Then
      frm.FileName = "gps_file"
   Else
      frm.FileName = "gps_" & Trim$(txtShowLicenseNum.Text)
   End If
   
   If mGpsFileName <> "" Then frm.OldFileName = mGpsFileName
   If mGpsFilePath = "" Then
      mGpsFilePath = CONST_TMP_PATH
   End If
   frm.path = mGpsFilePath
   frm.lastMode = mGpsFilemode
   Load frm
   
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   mGpsFileId = frm.FileID
   mGpsFileName = frm.FileName
   mGpsFilemode = frm.Filemode
   mGpsFilePath = frm.path
   'Keep Old ID for Delete File
   mOldGpsFileId = EQUIP.GpsFileID
   
   If mGpsFileId <> "" Then
      lblGpsFileStatus.Caption = "มีไฟล์หนังสือรับรองการติดตั้ง GPS"
      cmdFileGps.Caption = "รายละเอียดไฟล์หนังสือรับรองการติดตั้ง GPS"
   Else
      mGpsFileId = ""
      mGpsFileName = ""
      lblGpsFileStatus.Caption = "ไม่มีไฟล์หนังสือรับรองการติดตั้ง GPS"
      cmdFileGps.Caption = "เพิ่ม/แก้ไข ไฟล์หนังสือรับรองการติดตั้ง GPS"
   End If

BEFORE_EXIT:
   If Not frm Is Nothing Then Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFileGPS_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdImport_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim FileName As String
   Dim path As String
   Dim dlgImport As New frmEMSS102_imp
   Load dlgImport
   dlgImport.Show vbModal
      
   If dlgImport.GET_DLG_RESULT <> vbOK Then GoTo BEFORE_EXIT
   
   FileName = SelectFileImport(path)
   If FileName = "" Then GoTo BEFORE_EXIT
   
   If dlgImport.GET_IMPORT_TYPE = 1 Then
      If Not ImportFile(FileName) Then GoTo BEFORE_EXIT
   ElseIf dlgImport.GET_IMPORT_TYPE = 2 Then
      If Not ImportFileRepl(FileName) Then GoTo BEFORE_EXIT
   End If
   
   If MyMskDoh_idEnter Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Set dlgImport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set dlgImport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ImportFileRepl(path As String) As Boolean
   On Error GoTo ErrHandle

   Dim i As Long, j As Long, lngCount As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim cArrData As Collection
   Dim pData() As String
   Dim FileData As TextStream
   Dim clsImpF As New clsImportFile
   
   Dim lastDohId As String
   
   Dim inDohNo As String
   Dim inReplDohNo As String
   
   Dim tmp As String
   
   ImportFileRepl = False
   
   With clsImpF
      If Not .OpenFile(path, FileData, COL_IMPORT_REPL.C_COUNT) Then GoTo BEFORE_EXIT
      If Not .readFile(FileData) Then GoTo BEFORE_EXIT
      
      Set cArrData = .data
   End With
   
   If cArrData.count = 0 Then
      Call GetResMsg(0, GetMsg(Import_Data_Fail, "ไม่พบรายการที่จะนำเข้า"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   mFileBudgetEquipType = gCurrBudgetEquipType

   lngCount = 0
   For i = 1 To cArrData.count
      DoEvents
   
      ReDim pData(COL_IMPORT_REPL.C_COUNT) As String
      pData = cArrData(i)
         
      tmp = ""
      For j = 0 To COL_IMPORT_REPL.C_COUNT
         tmp = tmp & pData(j)
         If pData(j) <> "" Then Exit For
      Next j
      If Len(tmp) = 0 Then GoTo CONTINUE
      
      inDohNo = Replace$(pData(COL_IMPORT_REPL.C_DOH_NO), "-", "")
      inReplDohNo = Replace$(pData(COL_IMPORT_REPL.C_REPL_DOH_NO), "-", "")
      
      If Not ValidateEquipReplFileDetail(pData, i) Then GoTo BEFORE_EXIT

      If Not SASDAddVar_Array(gSaSc, lngSin, "DOH_NO", inDohNo, lngCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "FULL_DOH_NO", pData(COL_IMPORT_REPL.C_DOH_NO), lngCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REPL_DOH_NO", inReplDohNo, lngCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REPL_FULL_DOH_NO", pData(COL_IMPORT_REPL.C_REPL_DOH_NO), lngCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "REPL_DOH_YEAR", pData(COL_IMPORT_REPL.C_REPL_YEAR), lngCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "EQ_SET_TYPE_CODE", pData(COL_IMPORT_REPL.C_EQ_SET_TYPE_CODE), lngCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "EQ_TASK_CODE", pData(COL_IMPORT_REPL.C_EQ_TASK_CODE), lngCount) Then GoTo BEFORE_EXIT
      lngCount = lngCount + 1
      
      lastDohId = pData(COL_IMPORT_REPL.C_DOH_NO)
CONTINUE:
   Next i
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", lngCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
         
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   Screen.MousePointer = vbHourglass
   If Not CallService(gSaSc, "E1_ImpEquipRepl", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, Import_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Import(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   Call GetResMsg(0, GetMsg(Import_Complete), , vbInformation, MSG_TITLE_INFORMATION)
      
   mskDoh_id.Text = lastDohId
      
   ImportFileRepl = True

BEFORE_EXIT:
   Set clsImpF = Nothing
   Exit Function
ErrHandle:
   Set clsImpF = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ImportFileRepl")
   Err.Raise gErrhandler.LastErrNo, "ImportFileRepl", gErrhandler.LastErrMsg
End Function

Private Function ImportFile(path As String) As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim arrData As Collection
   Dim pData() As String
   Dim tmpData As String
   Dim i As Long
   Dim j As Long
   Dim tmp As String
   Dim sMonth As String
   Dim sYear As String
   Dim isHeader As Boolean
   Dim isDetail As Boolean
   ImportFile = False

   Dim cls As clsImportFile
   Set cls = New clsImportFile
   Dim FileData As TextStream
   Dim count As Long
   
   If Not cls.OpenFile(path, FileData, COL_IMPORT_DETAIL.count) Then GoTo BEFORE_EXIT
   If Not cls.readFile(FileData) Then GoTo BEFORE_EXIT

   Set arrData = cls.data
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   isDetail = False
   isHeader = False
   count = 0
   
   For i = 1 To arrData.count
      DoEvents

      ReDim pData(COL_IMPORT_DETAIL.count) As String
      
      pData = arrData(i)
      tmp = ""
      For j = 0 To COL_IMPORT_DETAIL.count
         tmp = tmp & pData(j)
         If pData(j) <> "" Then Exit For
      Next j
      If tmp = "" Then GoTo NEXT_LOOP
      
      If pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = FILE_BOOKMARK_HEADER Then GoTo NEXT_LOOP
      
      If Not isHeader And Not isDetail And pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = FILE_BOOKMARK_DATA_HEADER Then
         isHeader = True
         If Not ValidateFileHeader(pData, i) Then GoTo BEFORE_EXIT
         mFileBudgetEquipType = pData(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE)
         mImpOption = pData(COL_IMPORT_HEADER.IMPORT_OPTION)
         If Not SASDAddVar(gSaSc, pSASD, "IMPORT_OPTION", pData(COL_IMPORT_HEADER.IMPORT_OPTION)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", pData(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", pData(COL_IMPORT_HEADER.EQ_CON_NO)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_ORDER", pData(COL_IMPORT_HEADER.RECEIPT_ORDER)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", pData(COL_IMPORT_HEADER.EQ_TYPE_CODE)) Then GoTo BEFORE_EXIT
         GoTo NEXT_LOOP
      End If
      
      If isHeader And Not isDetail And pData(COL_IMPORT_DETAIL.DETAIL_BOOKMARK) = FILE_BOOKMARK_DEATIL Then
         isDetail = True
         GoTo NEXT_LOOP
      End If
      
      If Not ValidateFileDetail(pData, i) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_TASK_CODE", pData(COL_IMPORT_DETAIL.TASK_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_NO", Format_DohId(pData(COL_IMPORT_DETAIL.DOH_NO), False), count) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_GROUP_CODE", pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_COND_CODE", pData(COL_IMPORT_DETAIL.RENT_COND_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "OWNER_ORG_CODE", pData(COL_IMPORT_DETAIL.OWNER_ORG_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REG_TYPE_CODE", pData(COL_IMPORT_DETAIL.REG_TYPE_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "LICENSE_NUM", pData(COL_IMPORT_DETAIL.License_Num), count) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "LICENSE_TYPE", GetLicenseType(pData(COL_IMPORT_DETAIL.License_Num)), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "LICENSE_PRV_NAME", pData(COL_IMPORT_DETAIL.LICENSE_PRV_NAME), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "LICENSE_DATE", DateDMY2YMD(pData(COL_IMPORT_DETAIL.LICENSE_DATE)), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REG_EXP_DATE", DateDMY2YMD(pData(COL_IMPORT_DETAIL.Reg_Exp_Date)), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TAX_MONTH", pData(COL_IMPORT_DETAIL.TAX_MONTH), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CHASSIS_NUM", pData(COL_IMPORT_DETAIL.CHASSIS_NUM), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CHASSIS_POS", pData(COL_IMPORT_DETAIL.CHASSIS_POS), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ENGINE_NUM", pData(COL_IMPORT_DETAIL.ENGINE_NUM), count) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "ENGINE_POS", pData(COL_IMPORT_DETAIL.ENGINE_POS), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", pData(COL_IMPORT_DETAIL.Remark), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "USER_NAME", pData(COL_IMPORT_DETAIL.USER_NAME), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "FLAG_OBTAIN_EQUIP", pData(COL_IMPORT_DETAIL.FLAG_OBTAIN_EQUIP), count) Then GoTo BEFORE_EXIT
      If pData(COL_IMPORT_DETAIL.REPL_DOH_NO) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "REPL_DOH_NO", Format_Machine(pData(COL_IMPORT_DETAIL.REPL_DOH_NO), False), count) Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar_Array(gSaSc, pSASD, "REPL_DOH_NO", "", count) Then GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, pSASD, "REPL_DOH_YEAR", pData(COL_IMPORT_DETAIL.REPL_DOH_YEAR), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_SET_TYPE_CODE", pData(COL_IMPORT_DETAIL.EQ_SET_TYPE_CODE), count) Then GoTo BEFORE_EXIT
      
      count = count + 1
NEXT_LOOP:
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", count) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
   Screen.MousePointer = vbHourglass
   If Not CallService(gSaSc, "E1_ImpEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Import_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Import(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Call GetResMsg(0, GetMsg(Import_Complete), , vbInformation, MSG_TITLE_INFORMATION)
   
   mskDoh_id.Text = Format_DohId(gSaSc.SASDGetValue(rcode, "DOH_NO"))
      
   ImportFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportFile")
   Err.Raise gErrhandler.LastErrNo, "ImportFile", gErrhandler.LastErrMsg
End Function

Private Function GetLicenseType(License As String) As String
   On Error GoTo ErrHandle

   Dim str1 As String
   Dim str2 As String
   Dim str3 As String
   
   str1 = left$(License, 1)
   str2 = Mid$(License, 2, 1)
   str3 = Mid$(License, 3, 1)
   
   GetLicenseType = "-"
   '"กกก" "1กก" "กก" "1ก" "11" "ก" "-"
   If str3 = "" Then GoTo TWO_DIGIT
   
   If Not IsNumeric(str1) And Not IsNumeric(str2) And Not IsNumeric(str3) Then
      GetLicenseType = "กกก"
   ElseIf IsNumeric(str1) And Not IsNumeric(str2) And Not IsNumeric(str3) Then
      GetLicenseType = "1กก"
   End If
   
TWO_DIGIT:
   If str2 = "" Then GoTo ONE_DIGIT

   If Not IsNumeric(str1) And Not IsNumeric(str2) Then
      GetLicenseType = "กก"
   ElseIf IsNumeric(str1) And Not IsNumeric(str2) Then
      GetLicenseType = "1ก"
   ElseIf IsNumeric(str1) And IsNumeric(str2) Then
      GetLicenseType = "11"
   End If

ONE_DIGIT:
   If IsNumeric(str1) Then
      GetLicenseType = "1"
   Else
      GetLicenseType = "ก"
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLicenseType")
   Err.Raise gErrhandler.LastErrNo, "GetLicenseType", gErrhandler.LastErrMsg
End Function

Private Function ValidateFileDetail(pData() As String, row As Long) As Boolean
   On Error GoTo ErrHandle

   ValidateFileDetail = False
   Dim strMsg As String
   Dim dohLen As Long
   Dim i As Long
   strMsg = "\nบรรทัดที่ " & row + 1 & " "
   
   If mFileBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      dohLen = 14
   Else ' นอกเงินทุน
      dohLen = 13
   End If
   
   If mImpOption = "Y" And pData(COL_IMPORT_DETAIL.DOH_NO) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขรหัสกรม " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If mImpOption = "Y" And Len(Replace(pData(COL_IMPORT_DETAIL.DOH_NO), "-", "")) <> dohLen Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขรหัสกรม " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
'   If pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสกลุ่มค่าเช่า " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'   If Not IsNumeric(pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE)) Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสกลุ่มค่าเช่า [" & pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE) & "]" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'   If Len(pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE)) > 9 Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสกลุ่มค่าเช่า [" & pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE) & "]" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
   
   If pData(COL_IMPORT_DETAIL.RENT_COND_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทการคิดค่าเช่า " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If pData(COL_IMPORT_DETAIL.RENT_COND_CODE) <> "Y" And pData(COL_IMPORT_DETAIL.RENT_COND_CODE) <> "N" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประเภทการคิดค่าเช่า " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_DETAIL.OWNER_ORG_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสศูนย์เครื่องจักรกลต้นสังกัด " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Org_FullCode(pData(COL_IMPORT_DETAIL.OWNER_ORG_CODE), "รหัสศูนย์เครื่องจักรกลต้นสังกัด " & strMsg) Then GoTo BEFORE_EXIT

   If pData(COL_IMPORT_DETAIL.REG_TYPE_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสประเภทการจดทะเบียน " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT_DETAIL.REG_TYPE_CODE)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสประเภทการจดทะเบียน " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.REG_TYPE_CODE)) > 9 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสประเภทการจดทะเบียน " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   '   If pData(COL_IMPORT_DETAIL.License_Num) = "" Then
   '      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขทะเบียนเครื่องจักร " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
   '      GoTo BEFORE_EXIT
   '   End If
   If Len(pData(COL_IMPORT_DETAIL.License_Num)) > 10 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขทะเบียนเครื่องจักร " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
      
   '   If pData(COL_IMPORT_DETAIL.LICENSE_PRV_NAME) = "" And pData(COL_IMPORT_DETAIL.License_Num) <> "" Then
   '      Call GetResMsg(0, GetMsg(Missing_Data, "จังหวัดที่จดทะเบียน " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
   '      GoTo BEFORE_EXIT
   '   End If
   If Len(pData(COL_IMPORT_DETAIL.LICENSE_PRV_NAME)) > 250 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จังหวัดที่จดทะเบียน " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Len(pData(COL_IMPORT_DETAIL.LICENSE_DATE)) > 0 Then
      If Not Validate_Date(pData(COL_IMPORT_DETAIL.LICENSE_DATE), True, , "วันที่จดทะเบียน " & strMsg, , False) Then GoTo BEFORE_EXIT
   End If
   
   If Len(pData(COL_IMPORT_DETAIL.Reg_Exp_Date)) > 0 Then
      If Not Validate_Date(pData(COL_IMPORT_DETAIL.Reg_Exp_Date), True, , "วันสิ้นอายุภาษีล่าสุด " & strMsg, , False) Then GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_DETAIL.TAX_MONTH) <> "" And Not IsNumeric(pData(COL_IMPORT_DETAIL.TAX_MONTH)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "งวดภาษี " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If val(pData(COL_IMPORT_DETAIL.TAX_MONTH)) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "งวดภาษี " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_DETAIL.CHASSIS_NUM) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขตัวรถ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.CHASSIS_NUM)) > 30 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขตัวรถ " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_DETAIL.CHASSIS_POS) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งหมายเลขตัวรถ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.CHASSIS_POS)) > 30 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ตำแหน่งหมายเลขตัวรถ " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If pData(COL_IMPORT_DETAIL.ENGINE_NUM) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขเครื่องยนต์ที่จดทะเบียน " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.ENGINE_NUM)) > 30 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขเครื่องยนต์ที่จดทะเบียน " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_DETAIL.ENGINE_POS) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งหมายเลขเครื่องยนต์ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.ENGINE_POS)) > 30 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ตำแหน่งหมายเลขเครื่องยนต์ " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Len(pData(COL_IMPORT_DETAIL.ENGINE_POS)) > 50 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเหตุ/ประจำอยู่ที่ " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_DETAIL.EQ_SET_TYPE_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสชุดเครื่องจักรกล " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.EQ_SET_TYPE_CODE)) <> 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสชุดเครื่องจักรกล " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   Dim errEqSetType As Boolean
   errEqSetType = False
   For i = 0 To UBound(mCboSetType)
      errEqSetType = False
      If pData(COL_IMPORT_DETAIL.EQ_SET_TYPE_CODE) = mCboSetType(i, 0) Then Exit For
      errEqSetType = True
   Next i
   
   If errEqSetType = True Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสชุดเครื่องจักรกล " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_DETAIL.FLAG_OBTAIN_EQUIP) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทการได้มา " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.FLAG_OBTAIN_EQUIP)) <> 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประเภทการได้มา " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_DETAIL.FLAG_OBTAIN_EQUIP) <> "I" And pData(COL_IMPORT_DETAIL.FLAG_OBTAIN_EQUIP) <> "U" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประเภทการได้มา " & strMsg, "โปรดระบุใหม่[I:  เพิ่มเติม (เครื่องจักรใหม่) ,U: ทดแทน (เครื่องจักรทดแทน)]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If pData(COL_IMPORT_DETAIL.FLAG_OBTAIN_EQUIP) = "U" Then
      If Not Validate_Machine(pData(COL_IMPORT_DETAIL.REPL_DOH_NO), True, _
         "รหัสอ้างอิงหมายเลขเครื่องจักรกลที่ถูกทดแทน " & strMsg) Then GoTo BEFORE_EXIT
   End If
   If pData(COL_IMPORT_DETAIL.REPL_DOH_YEAR) = "" And IIf(pData(COL_IMPORT_DETAIL.ENGINE_POS) = "U", True, False) Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณที่ทดแทน " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.REPL_DOH_YEAR)) <> 4 And pData(COL_IMPORT_DETAIL.REPL_DOH_YEAR) <> "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณที่ทดแทน " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT_DETAIL.REPL_DOH_YEAR)) And pData(COL_IMPORT_DETAIL.REPL_DOH_YEAR) <> "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณที่ทดแทน " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   Dim errEqTask As Boolean
   errEqTask = False
   For i = 0 To UBound(mTask)
      errEqTask = False
      If pData(COL_IMPORT_DETAIL.TASK_CODE) = mTask(i, CONST_TASK_CODE) Then Exit For
      errEqTask = True
   Next i
   
   If errEqTask And pData(COL_IMPORT_DETAIL.TASK_CODE) <> "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสลักษณะงานเครื่องจักรกล " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   ValidateFileDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFileDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateFileDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateEquipReplFileDetail(pData() As String, row As Long) As Boolean
   On Error GoTo ErrHandle

   ValidateEquipReplFileDetail = False
   Dim strMsg As String
   Dim dohLen As Long
   Dim i As Long
   strMsg = "\nบรรทัดที่ " & row + 1 & " "
   
   If mFileBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      dohLen = 14
   Else ' นอกเงินทุน
      dohLen = 13
   End If
   
   If pData(COL_IMPORT_REPL.C_DOH_NO) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขรหัสกรม " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If Len(Replace(pData(COL_IMPORT_REPL.C_DOH_NO), "-", "")) <> dohLen Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขรหัสกรม " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_REPL.C_REPL_DOH_NO) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขรหัสกรมที่ถูกทดแทน " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If Len(Replace(pData(COL_IMPORT_REPL.C_REPL_DOH_NO), "-", "")) <> dohLen Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขรหัสกรมที่ถูกทดแทน " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_REPL.C_REPL_YEAR) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณที่ทดแทน " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_REPL.C_REPL_YEAR)) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณที่ทดแทน " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT_REPL.C_REPL_YEAR)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณที่ทดแทน " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If pData(COL_IMPORT_REPL.C_EQ_SET_TYPE_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสชุดเครื่องจักรกล " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_REPL.C_EQ_SET_TYPE_CODE)) <> 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสชุดเครื่องจักรกล " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   Dim errEqSetType As Boolean
   errEqSetType = False
   For i = 0 To UBound(mCboSetType)
      errEqSetType = False
      If pData(COL_IMPORT_REPL.C_EQ_SET_TYPE_CODE) = mCboSetType(i, 0) Then Exit For
      errEqSetType = True
   Next i
   
   If errEqSetType Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสชุดเครื่องจักรกล " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If pData(COL_IMPORT_REPL.C_EQ_TASK_CODE) <> "" Then
      If Len(pData(COL_IMPORT_REPL.C_EQ_TASK_CODE)) <> 1 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสลักษณะงานเครื่องจักรกล " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

      Dim errEqTask As Boolean
      errEqTask = False
      For i = 0 To UBound(mTask)
         errEqTask = False
         If pData(COL_IMPORT_REPL.C_EQ_TASK_CODE) = mTask(i, CONST_TASK_CODE) Then Exit For
         errEqTask = True
      Next i

      If errEqTask Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสลักษณะงานเครื่องจักรกล " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateEquipReplFileDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEquipReplFileDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateEquipReplFileDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateFileHeader(pData() As String, row As Long) As Boolean
   On Error GoTo ErrHandle

   ValidateFileHeader = False
   Dim strMsg As String
   
   strMsg = " บรรทัดที่ " & row + 1 & " "
   
   If pData(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทเงินเครื่องจักรกล " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE) <> gCurrBudgetEquipType Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประเภทเงินเครื่องจักรกล " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_HEADER.EQ_CON_NO) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่สัญญา " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_HEADER.EQ_CON_NO)) > 40 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่สัญญา " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If pData(COL_IMPORT_HEADER.RECEIPT_ORDER) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่ตรวจรับ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(pData(COL_IMPORT_HEADER.RECEIPT_ORDER)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่ตรวจรับ " & strMsg, "[ตัวเลข]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Format_Number(pData(COL_IMPORT_HEADER.RECEIPT_ORDER), 0, False) > 99 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่ตรวจรับ " & strMsg, "ไม่เกิน 99"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_HEADER.EQ_TYPE_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกล " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(pData(COL_IMPORT_HEADER.EQ_TYPE_CODE)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกล " & strMsg, "[ตัวเลข]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Format_Number(pData(COL_IMPORT_HEADER.EQ_TYPE_CODE), 0, False) > 99 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกล " & strMsg, "ไม่เกิน 99"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_HEADER.IMPORT_OPTION) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "มีรหัสกรมแล้ว " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If pData(COL_IMPORT_HEADER.IMPORT_OPTION) <> "Y" And pData(COL_IMPORT_HEADER.IMPORT_OPTION) <> "N" Then
      
      Call GetResMsg(0, GetMsg(Invalid_Data, "มีรหัสกรมแล้ว " & strMsg, "Y = มีหมายเลขรหัสกรมแล้ว  N = กำหนดหมายเลขรหัสกรมใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   ValidateFileHeader = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFileHeader")
   Err.Raise gErrhandler.LastErrNo, "ValidateFileHeader", gErrhandler.LastErrMsg
End Function

Private Sub cmdInsurCls_Click()
On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As New frmEMSS194
   frm.ImpFileDataType = fInsur
   
   If mInsurClsFilemode = fAdd Or mInsurClsFilemode = fEdit Or mInsurClsFilemode = fDelete Then
      frm.FileID = mInsurClsFileId
   Else
      frm.FileID = EQUIP.insurClsFileId
   End If
   
   If mInsurClsFileName <> "" Then
      frm.FileName = mInsurClsFileName
   ElseIf Trim$(txtInsurClsNo.Text) = "" Then
      frm.FileName = "insurance_class_file"
   Else
      frm.FileName = Trim$(txtInsurClsNo.Text)
   End If

   If mInsurClsFileName <> "" Then frm.OldFileName = mInsurClsFileName
   If mInsurClsFilePath = "" Then
      mInsurClsFilePath = CONST_TMP_PATH
   End If
   frm.path = mInsurClsFilePath
   frm.lastMode = mInsurClsFilemode
   Load frm
   
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   mInsurClsFileId = frm.FileID
   mInsurClsFileName = frm.FileName
   mInsurClsFilemode = frm.Filemode
   mInsurClsFilePath = frm.path
   'Keep Old ID for Delete File
   mOldInsurClsFileId = EQUIP.insurClsFileId
   
   If mInsurClsFileId <> "" Then
      lblInsurClsFileStatus.Caption = "มีไฟล์กรมธรรม์"
      cmdInsurCls.Caption = "รายละเอียดไฟล์กรมธรรม์"
   Else
      mInsurClsFileId = ""
      mInsurClsFileName = ""
      lblInsurClsFileStatus.Caption = "ไม่มีไฟล์กรมธรรม์"
      cmdInsurCls.Caption = "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
   End If

BEFORE_EXIT:
   If Not frm Is Nothing Then Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInsurCls_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdInsurClsCop_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS174
   Set frm = New frmEMSS174
   
   frm.Show vbModal
   
   If frm.LoadFormCancel Then GoTo BEFORE_EXIT
   
   txtInsurClsCop.Text = frm.COMPANY_NAME
   mINSUR_CLS_COP_CODE = frm.COMPANY_CODE

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInsurClsCop_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFileRegister_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As New frmEMSS194
   frm.ImpFileDataType = fRegister
   
   If mRegisterFilemode = fAdd Or mRegisterFilemode = fEdit Or mRegisterFilemode = fDelete Then
      frm.FileID = mRegisterFileId
   Else
      frm.FileID = EQUIP.registerFileId
   End If
   
   If mRegisterFileName <> "" Then
      frm.FileName = mRegisterFileName
   ElseIf Trim$(txtShowLicenseNum.Text) = "" Then
      frm.FileName = "register_file"
   Else
      frm.FileName = Trim$(txtShowLicenseNum.Text)
   End If
   
   If mRegisterFileName <> "" Then frm.OldFileName = mRegisterFileName
   If mRegisterFilePath = "" Then
      mRegisterFilePath = CONST_TMP_PATH
   End If
   frm.path = mRegisterFilePath
   frm.lastMode = mRegisterFilemode
   Load frm
   
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   mRegisterFileId = frm.FileID
   mRegisterFileName = frm.FileName
   mRegisterFilemode = frm.Filemode
   mRegisterFilePath = frm.path
   'Keep Old ID for Delete File
   mOldRegisterFileId = EQUIP.registerFileId
   
   If mRegisterFileId <> "" Then
      lblRegisterFileStatus.Caption = "มีไฟล์ใบคู่มือจดทะเบียนรถ"
      cmdFileRegister.Caption = "รายละเอียดไฟล์ใบคู่มือจดทะเบียนรถ"
   Else
      mRegisterFileId = ""
      mRegisterFileName = ""
      lblRegisterFileStatus.Caption = "ไม่มีไฟล์ใบคู่มือจดทะเบียนรถ"
      cmdFileRegister.Caption = "เพิ่ม/แก้ไข ไฟล์ใบคู่มือจดทะเบียนรถ"
   End If

BEFORE_EXIT:
   If Not frm Is Nothing Then Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFileRegister_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdInsurLaw_Click()
On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As New frmEMSS194
   frm.ImpFileDataType = fInsur
   
   If mInsurLawFilemode = fAdd Or mInsurLawFilemode = fEdit Or mInsurLawFilemode = fDelete Then
      frm.FileID = mInsurLawFileId
   Else
      frm.FileID = EQUIP.insurLawFileId
   End If
   
   If mInsurLawFileName <> "" Then
      frm.FileName = mInsurLawFileName
   ElseIf Trim$(txtInsurLawNo.Text) = "" Then
      frm.FileName = "insurance_law_file"
   Else
      frm.FileName = Trim$(txtInsurLawNo.Text)
   End If

   If mInsurLawFileName <> "" Then frm.OldFileName = mInsurLawFileName
   If mInsurLawFilePath = "" Then
      mInsurLawFilePath = CONST_TMP_PATH
   End If
   frm.path = mInsurLawFilePath
   frm.lastMode = mInsurLawFilemode
   Load frm
   
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   mInsurLawFileId = frm.FileID
   mInsurLawFileName = frm.FileName
   mInsurLawFilemode = frm.Filemode
   mInsurLawFilePath = frm.path
   'Keep Old ID for Delete File
   mOldInsurLawFileId = EQUIP.insurLawFileId
   
   If mInsurLawFileId <> "" Then
      lblInsurLawFileStatus.Caption = "มีไฟล์กรมธรรม์"
      cmdInsurLaw.Caption = "รายละเอียดไฟล์กรมธรรม์"
   Else
      mInsurLawFileId = ""
      mInsurLawFileName = ""
      lblInsurLawFileStatus.Caption = "ไม่มีไฟล์กรมธรรม์"
      cmdInsurLaw.Caption = "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
   End If

BEFORE_EXIT:
   If Not frm Is Nothing Then Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInsurLaw_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdInsurLawCop_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS174
   Set frm = New frmEMSS174
   
   frm.Show vbModal
   
   If frm.LoadFormCancel Then GoTo BEFORE_EXIT
   txtInsurLawCop.Text = frm.COMPANY_NAME
   mINSUR_LAW_COP_CODE = frm.COMPANY_CODE

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInsurLawCop_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_id_Click()
   On Error GoTo ErrHandle

   On Error GoTo ErrHandle

   Dim frm As frmEMSS138
   Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = gSTATUS_OK
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      mORG_ID = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      MskOrg_id = Format_Org(sData)
      txtOrg_name.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If MskOrg_id.enabled Then MskOrg_id.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle

   Dim mclsArray As clsReport
   Dim sCoh_no As String
   Dim ErrCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   sCoh_no = Trim$(Format_DohId(Trim$(mskDoh_id.Text), False))
   sCoh_no = Mid(sCoh_no, 1, 2) & Mid(sCoh_no, 8)
   
   '#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF101
   Set mclsArray.VSPrinter = frmPreview.mSVSP
   '   Set mclsArray.CGridArray = mArray

   Call mclsArray.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call mclsArray.AddParam(sCoh_no, "DOH_NO")
   
   '############# Preview Report ################
   If Not mclsArray.Previews(ErrCode) Then GoTo BEFORE_EXIT
   
   '############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
BEFORE_EXIT:
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frmPreview Is Nothing Then mLock.UnlockUI
   If Not mclsArray Is Nothing Then mLock.UnlockUI
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdPrintPolicy_Click()
   On Error GoTo ErrHandle

   Dim mclsArray As clsReport
   Dim sCoh_no As String
   Dim ErrCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   sCoh_no = Trim$(Format_DohId(Trim$(mskDoh_id.Text), False))
   sCoh_no = Mid(sCoh_no, 1, 2) & Mid(sCoh_no, 8)
   
   '#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF101_1
   Set mclsArray.VSPrinter = frmPreview.mSVSP
   '   Set mclsArray.CGridArray = mArray

   Call mclsArray.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call mclsArray.AddParam(sCoh_no, "DOH_NO")
   
   '############# Preview Report ################
   If Not mclsArray.Previews(ErrCode) Then GoTo BEFORE_EXIT
   
   '############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
BEFORE_EXIT:
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frmPreview Is Nothing Then mLock.UnlockUI
   If Not mclsArray Is Nothing Then mLock.UnlockUI
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintPolicy_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdImg_Click()
   Dim frm As frmEMSS118
   Dim mFileID As String
   Dim mFileType As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm = New frmEMSS118

   frm.gFromShow = True
   frm.gCON_NO = Trim$(txtCon_no.Text)
   frm.gDOH_NO = Trim$(mskDoh_id.Text)
   frm.gFileID = Trim$(mIMAGE_ID)
   frm.gFileType = Trim$(mIMAGE_TYPE)
   frm.gCON_ID = Trim$(mEQ_CON_ID)

   frm.Show vbModal
   mIMAGE_POSITION = ""
   mIMAGE_POSITION = Trim$(frm.gIMAGE_POSITION)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoh_id_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   msForm = SCREEN_ID
   Call MyDoh_idClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyDoh_idClick()
   On Error GoTo ErrHandle

   Dim frm As frmEMSS128
   Dim sFormat As String
   Dim intLenght As Long
   Dim sDoh_No As String

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = mConstMachineFormat14
      intLenght = 14
   Else 'นอกเงินทุน
      sFormat = mConstMachineFormat13
      intLenght = 13
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      sDoh_No = frm.EQ_DOH_NO
      If Len(Replace(Replace(sDoh_No, "-", ""), "_", "")) < intLenght Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label2), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cmdDoh_id.enabled Then cmdDoh_id.SetFocus
         GoTo BEFORE_EXIT
      End If
      iMode = initial
      mskDoh_id.Text = sDoh_No
      If Not MyMskDoh_idEnter Then GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI
   If mskDoh_id.enabled Then mskDoh_id.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDoh_idClick")
   Err.Raise gErrhandler.LastErrNo, "MyDoh_idClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCon_no_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MyCmdCon_noClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCon_no_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyCmdCon_noClick() As Boolean
   On Error GoTo ErrHandle

   Dim frm As frmEMSS127
   Set frm = New frmEMSS127
   Load frm
   'Filter by Budget_Equip_Type 23/03/2004
   frm.gBUDGET_EQUIP_TYPE = gSelectBudget
   
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtCon_no.Text = frm.gCONNO
      mEQ_CON_ID = frm.gCONID
      If Not LoadDataCon_no Then ClearFieldNonCleartxtCon_no: mLock.UnlockUI:   If txtCon_no.enabled Then txtCon_no.SetFocus: GoTo BEFORE_EXIT
      txtEnMake_id.Locked = False
      cmdEng_Make.enabled = True
      cmdDoh_no.enabled = True
   ElseIf Not bHaveCon Then
      txtEnMake_id.Locked = True
      cmdEng_Make.enabled = False
      cmdDoh_no.enabled = False
      bHaveCon = False
   End If
   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdDoc_noClick")
   Err.Raise gErrhandler.LastErrNo, "MyCmdDoc_noClick", gErrhandler.LastErrMsg
End Function


Private Sub cmdSave_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   cmdSave.enabled = False
   If Not MycmdSaveClick Then GoTo BEFORE_EXIT
      
BEFORE_EXIT:
   cmdSave.enabled = True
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

   Call MyDoh_idClick
   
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

Private Sub cmdStopDate_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskStopDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdStopDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   Call Refresh_Tab_Control(Me)
   If bFromLoad Then
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      bFromLoad = False: GoTo BEFORE_EXIT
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

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   Set mGridEX2 = New CGridEX
   Set mArray2 = New CgrdArray
   
   Set mGridEX3 = New CGridEX
   Set mArray3 = New CgrdArray

   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDoh_id.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   opt2.tag = "ADD-NEW"
   opt1.tag = "ADD-OLD"
   cmdInsurLaw.tag = "UPLOAD"
   cmdInsurCls.tag = "UPLOAD"
   cmdFileRegister.tag = "UPLOAD"
   cmdFileGps.tag = "UPLOAD"
   cmdImport.tag = "IMPORT"
   cmdExport.tag = "EXPORT"
   'cmdInsurCls.tag = ""
   
   Call InitForm_Style(Me, True, True, True)
   
   currDate = Mid$(gCurrentDateTime, 1, 10)
   currDate = ThaiDate(currDate)
   
   If cBoolTag(opt1.tag) Or cBoolTag(opt2.tag) Then
      cmdAdd.tag = gPERMISSION_ENABLED
   Else
      '  cmdAdd.tag = gPERMISSION_DISABLED
   End If
   
   If cBoolTag(opt1.tag) Then
      opt1.value = True
   Else
      opt2.value = True
   End If
   
   Call initGrid
   Call initGrid2
   Call InitGrid3
   iMode = initial

   Call SetTab

   mskDohNo.Mask = GetDohMask()
   mskDohNoFrom.Mask = GetDohMask()
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDoh_id.Mask = mConstMachineMask14
   Else ' นอกเงินทุน
      mskDoh_id.Mask = mConstMachineMask13
   End If
   
   MskOrg_id.Mask = gConstOrg
   BUDGET_EQUIP_TYPE = gSelectBudget
   Org_ID = gUser.Org_ID
   org_center = gUser.org_center

   mCheckFromLoad = True
   stbDetail.Selected(0) = True
   stbDetail.ShowMenu
   Call SetCombo
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   mCheckFromLoad = False
   bFromLoad = True
   mInsurLawFileName = ""
   mInsurClsFileName = ""
   mRegisterFileName = ""
   
   lblInsurClsFileStatus.MousePointer = 99
   lblInsurClsFileStatus.MouseIcon = LoadResPicture(102, vbResIcon)
   lblInsurLawFileStatus.MousePointer = 99
   lblInsurLawFileStatus.MouseIcon = LoadResPicture(102, vbResIcon)
   lblRegisterFileStatus.MousePointer = 99
   lblRegisterFileStatus.MouseIcon = LoadResPicture(102, vbResIcon)
   lblGpsFileStatus.MousePointer = 99
   lblGpsFileStatus.MouseIcon = LoadResPicture(102, vbResIcon)
   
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

Private Sub SelectCondition()
   On Error GoTo ErrHandle
           
   '     opt2.Value = True
   mskDoh_id.BackColor = vbWhite
   mskDoh_id.enabled = True
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectCondition")
   Err.Raise gErrhandler.LastErrNo, "SelectCondition", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle
   Dim bAddContinue As Boolean
   Dim contractDate As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox("ต้องการบันทึกเครื่องจักรต่อจากรายการก่อนหน้า ใช่หรือไม่", vbOKCancel, MSG_TITLE_QUESTION) = vbCancel Then
      bAddContinue = False
      Call ClearField
   Else
      Call ClearField_For_AddContinue
      'เก็บค่าจาก Control ไว้ก่อน เนื่องจาก SetButton มีการ Clear ข้อมูล ทำให้หลังจาก Call SetButton ต้อง Set ค่ากลับ
      bAddContinue = True
      contractDate = mskDate(8).Text
   End If

   txtLocation_rent.Text = ""
   txtLocation_rent_name.Text = ""
   txtNum_motor_first.Text = ""
   
   mskDohNo.Text = ClearMskEd(mskDohNo)
   txtReplDohYear.Text = ""
   
   iMode = Add
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   'Set ค่ากลับ
   If bAddContinue = True Then
      mskDate(8).Text = contractDate
   End If
   
   If opt1.value Then
      Call GetResMsg(0, "การเพิ่มเครื่องจักรกลมีหมายเลขรหัสกรมแล้ว ใช้สำหรับเครื่องจักรกลที่เลข Running น้อยกว่าเลขปัจจุบัน ในระบบ", , vbInformation, MSG_TITLE_INFORMATION)
   End If
   
   Call ClearEquipForAdd
   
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
   
   If iMode = Add Then
      Call ClearField
      iMode = initial
   ElseIf iMode = edit Then
      mskDoh_id.Text = mCheckMskDoh
      Call ClearField_Except_MskDoh
      cmdCancel.enabled = False
      If Not LoadDataMskDoh_id Then iMode = initial: GoTo BEFORE_EXIT
      cmdCancel.enabled = True
      iMode = Ready
   Else
      iMode = Ready
   End If
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   cmdPrintPolicy.enabled = cmdPrint.enabled
   Call MyOptionClick
   
   cmdDoh_id.enabled = cBoolTag(cmdDoh_id.tag)
   cmdSearch.enabled = cBoolTag(cmdSearch.tag)
   mskDoh_id.BackColor = vbWhite
   mskDoh_id.enabled = True
   opt1.value = True
   If mskDoh_id.enabled Then mskDoh_id.SetFocus
   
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
   
   mCheckMskDoh = Trim$(mskDoh_id.Text)
   iMode = edit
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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle

   Call stbDetail.UsrTabTerminate_EX
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set mGridEX2 = Nothing
   Set mArray2 = Nothing
   '   Set frmEMSS138 = Nothing
   '   Set frmEMSS128 = Nothing
   '   Set frmEMSS118 = Nothing
   Set frmEMSS102 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub lblGpsFileStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmFile As New frmEMSS194

   If mGpsFileId = "" Then GoTo BEFORE_EXIT
   If mGpsFileName = "" Then
      If Trim$(txtShowLicenseNum.Text) = "" Then
         mGpsFileName = "gps_file.pdf"
      Else
         mGpsFileName = "gps_" & Trim$(txtShowLicenseNum.Text) & ".pdf"
      End If
      mGpsFilePath = CONST_TMP_PATH
   End If
   
   Call frmFile.OpenFile(fGps, mGpsFileId, mGpsFilePath, mGpsFileName)
   
BEFORE_EXIT:
   If Not frmFile Is Nothing Then Unload frmFile
   Set frmFile = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "lblGpsFileStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub lblRegisterFileStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmFile As New frmEMSS194

   If mRegisterFileId = "" Then GoTo BEFORE_EXIT
   If mRegisterFileName = "" Then
      If Trim$(txtShowLicenseNum.Text) = "" Then
         mRegisterFileName = "register_file.pdf"
      Else
         mRegisterFileName = Trim$(txtShowLicenseNum.Text) & ".pdf"
      End If
      mRegisterFilePath = CONST_TMP_PATH
   End If
   
   Call frmFile.OpenFile(fRegister, mRegisterFileId, mRegisterFilePath, mRegisterFileName)
   
BEFORE_EXIT:
   If Not frmFile Is Nothing Then Unload frmFile
   Set frmFile = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "lblRegisterFileStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub lblInsurClsFileStatus_Click()
On Error GoTo ErrHandle
   'Dim path As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmFile As New frmEMSS194

   If mInsurClsFileId = "" Then GoTo BEFORE_EXIT
   If mInsurClsFileName = "" Then
      If Trim$(txtInsurClsNo.Text) = "" Then
         mInsurClsFileName = "insurance_class_file.pdf"
      Else
        mInsurClsFileName = Trim$(txtInsurClsNo.Text) & ".pdf"
      End If
      mInsurClsFilePath = CONST_TMP_PATH
   End If

   Call frmFile.OpenFile(fInsur, mInsurClsFileId, mInsurClsFilePath, mInsurClsFileName)
   
BEFORE_EXIT:
   If Not frmFile Is Nothing Then Unload frmFile
   Set frmFile = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "lblInsurClsFileStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub lblInsurLawFileStatus_Click()
On Error GoTo ErrHandle
   'Dim path As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmFile As New frmEMSS194

   If mInsurLawFileId = "" Then GoTo BEFORE_EXIT
   If mInsurLawFileName = "" Then
      If Trim$(txtInsurLawNo.Text) = "" Then
         mInsurLawFileName = "insurance_law_file.pdf"
      Else
        mInsurLawFileName = Trim$(txtInsurLawNo.Text) & ".pdf"
      End If
      mInsurLawFilePath = CONST_TMP_PATH
   End If

   Call frmFile.OpenFile(fInsur, mInsurLawFileId, mInsurLawFilePath, mInsurLawFileName)
   
BEFORE_EXIT:
   If Not frmFile Is Nothing Then Unload frmFile
   Set frmFile = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "lblInsurLawFileStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
   On Error GoTo ErrHandle
   
   If Index = CD_REG_EXP_DATE Then
      cboReason.enabled = False
      cboReason.listindex = -1
      cboReason.Text = ""
      
      If mskDate(CD_REG_EXP_DATE).Text <> gConstMskDate Then
         If InStr(mskDate(CD_REG_EXP_DATE).Text, "_") > 0 Then
            GoTo BEFORE_EXIT
         End If
         If Not Validate_Date(mskDate(CD_REG_EXP_DATE).Text, True, , "วันสิ้นอายุภาษีล่าสุด", , False) Then
            mLock.UnlockUI
            If mskDate(CD_REG_EXP_DATE).enabled Then mskDate(CD_REG_EXP_DATE).SetFocus
            GoTo BEFORE_EXIT
         End If
         If DateCompare(currDate, mskDate(CD_REG_EXP_DATE).Text) < 0 Then
            cboReason.enabled = True
            cboReason.listindex = 1
         Else
            cboReason.enabled = False
         End If
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_LostFocus(Index As Integer)
   On Error GoTo ErrHandle
   
   'If Index = CD_REG_EXP_DATE And

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDoh_id_Change()
   On Error GoTo ErrHandle
   Dim bEnable As Boolean
   
   bEnable = mskDoh_id.enabled
   
   If iMode = Ready Then
      Call ClearField_Except_MskDoh
      iMode = initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   mskDoh_id.enabled = bEnable
   If bEnable Then mskDoh_id.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyMskDoh_idEnter() As Boolean
   On Error GoTo ErrHandle

   Dim sFormat As String

   MyMskDoh_idEnter = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = mConstMachineFormat14
   Else 'นอกเงินทุน
      sFormat = mConstMachineFormat13
   End If
   Call ClearGrid
   If mskDoh_id.Text = sFormat Then GoTo BEFORE_EXIT
   If Not ValidateMskDoh_id Then GoTo BEFORE_EXIT
   If Not LoadDataMskDoh_id Then Call ClearField_Except_MskDoh: GoTo BEFORE_EXIT
   '01/07/2004 Taweewat call cleargrid
   
   If Not LoadDataIntoGrid Then Call ClearGrid

   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   mLock.UnlockUI
   If mskDoh_id.enabled Then mskDoh_id.SetFocus
   
   MyMskDoh_idEnter = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyMskDoh_idEnter")
   Err.Raise gErrhandler.LastErrNo, "MyMskDoh_idEnter", gErrhandler.LastErrMsg
End Function

Private Sub ClearGrid()
   On Error GoTo ErrHandle

   mArray.Clear
   'mGridEX.Rebind
   mGridEX.DataClear
   mArray2.Clear
   'mGridEX2.Rebind
   mGridEX2.DataClear
   mArray3.Clear
   'mGridEX3.Rebind
   mGridEX3.DataClear

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub MskDoh_id_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDoh_id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDoh_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskDoh_id_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not CheckKeyDown_Permission(cmdDoh_id.tag, KeyCode) Then GoTo BEFORE_EXIT
      If MyMskDoh_idEnter Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDohNo_Change()
   On Error GoTo ErrHandle

   mReplDohId = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDohNo_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDoh_id)
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDohNo_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call GetDOH(mskDohNo.Text, BUDGET_EQUIP_TYPE, mReplDohId)
   
   If mDoh_ID = mReplDohId Then
      Call MsgBox("หมายเลขถูกทดแทนซ้ำกับหมายเลขเครื่องจักรกล โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDohNoFrom_Change()
   On Error GoTo ErrHandle

   If iMode <> Ready Then mFromDohId = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNoFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDohNoFrom_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call GetDOH(mskDohNoFrom.Text, BUDGET_EQUIP_TYPE, mFromDohId)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNoFrom_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg_id_Change()
   On Error GoTo ErrHandle

   txtOrg_name.Text = ""
   mORG_ID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg_id_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrg_id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "MskOrg_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskOrg_id_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If MskOrg_id = gConstOrgFormat Then GoTo BEFORE_EXIT
      If Not Validate_Org(MskOrg_id, , Label9.Caption) Then mLock.UnlockUI: If mskDoh_id.enabled Then mskDoh_id.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg Then mLock.UnlockUI:  If MskOrg_id.enabled Then MskOrg_id.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub opt2_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      Call ClearField
   End If
   'Parinya 20/10/2004
   '   Call MyOptionClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "opt2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub opt1_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      Call ClearField
   End If
   'Parinya 20/10/2004
   '   Call MyOptionClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "opt1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyOptionClick()
   On Error GoTo ErrHandle

   If iMode = Add Then
      If opt1.value = True Then
         cmdDoh_id.enabled = cBoolTag(cmdDoh_id.tag)
         cmdSearch.enabled = cBoolTag(cmdSearch.tag)
         mskDoh_id.BackColor = vbWhite
         mskDoh_id.enabled = True
         opt1.value = True
         mLock.UnlockUI
         If mskDoh_id.enabled Then mskDoh_id.SetFocus
      Else
         cmdDoh_id.enabled = False
         'cmdSearch.enabled = False
         mskDoh_id.BackColor = &HE0E0E0
         mskDoh_id.enabled = False
         opt2.value = True
         mLock.UnlockUI
         If txtCon_no.enabled Then txtCon_no.SetFocus
      End If
   End If
      
'   If opt1.value = True Then
'      cmdDoh_id.enabled = cBoolTag(cmdDoh_id.tag)
'      cmdSearch.enabled = cBoolTag(cmdSearch.tag)
'      mskDoh_id.BackColor = vbWhite
'      mskDoh_id.enabled = True
'      opt1.value = True
'      mLock.UnlockUI
'      If mskDoh_id.enabled Then mskDoh_id.SetFocus
'   Else
'      cmdDoh_id.enabled = False
'      'cmdSearch.enabled = False
'      mskDoh_id.BackColor = &HE0E0E0
'      mskDoh_id.enabled = False
'      opt2.value = True
'      mLock.UnlockUI
'      If txtCon_no.enabled Then txtCon_no.SetFocus
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyOptionClick")
   Err.Raise gErrhandler.LastErrNo, "MyOptionClick", gErrhandler.LastErrMsg
End Sub

Private Sub optInsurCls1_Click()
   On Error GoTo ErrHandle

   Call optClsClick(CONST_INSUR_PRICE_1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optInsurCls1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optInsurCls2_Click()
   On Error GoTo ErrHandle
   
   Call optClsClick(CONST_INSUR_PRICE_2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optInsurCls2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function optClsClick(value As Long) As Boolean
   On Error GoTo ErrHandle
   
   If (cboInsurClsType.listindex < 0) Or (cboInsurClsType.listindex > UBound(mCboInsurClsType)) Then
      GoTo BEFORE_EXIT
   End If
   
   txtInsurClsPrice.Text = mCboInsurClsType(cboInsurClsType.listindex, value)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optClsClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub optInsurCls3_Click()
   On Error GoTo ErrHandle

   Call optClsClick(CONST_INSUR_PRICE_3)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optInsurCls3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optInsurCls4_Click()
   On Error GoTo ErrHandle

   Call optClsClick(CONST_INSUR_PRICE_3_PLUS)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optInsurCls4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartCommand1_Click()

End Sub

Private Sub stbDetail_Click(Index As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   fraMachineDetail.Visible = False
   fraPro_Car.Visible = False
   fraAdd_Cus.Visible = False
   fraRate_Rent.Visible = False
   frmTax.Visible = False
   frmInsurancePolicy.Visible = False
   fraUpgrade.Visible = False
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code And Index > 2 Then Index = Index + 1
   Select Case Index
      Case 0
         fraMachineDetail.Visible = True
         
      Case 1
         fraPro_Car.Visible = True
         
      Case 2
         fraAdd_Cus.Visible = True
         
      Case 3
         fraRate_Rent.Visible = True
         
      Case 4
         frmTax.Visible = True
         txtShowLicenseNum.Text = txtCar_id.Text
      Case 5
         frmInsurancePolicy.Visible = True
      Case 6
         fraUpgrade.Visible = True
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTab()
   On Error GoTo ErrHandle

   opt1.BackColor = &HC0FFFF
   opt2.BackColor = &HC0FFFF

   cmdDate(CD_DOC_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_INSUR_CLS_EFF_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_INSUR_CLS_EXP_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_INSUR_LAW_EFF_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_INSUR_LAW_EXP_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_LICENSE_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_REG_EXP_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdStopDate.Picture = LoadResPicture("CALENDAR", 0)
      
   Call stbDetail.AddMenu("ข้อมูลเครื่องจักรกล")
   Call stbDetail.AddMenu("ข้อมูลเพิ่มเติม")
   Call stbDetail.AddMenu("ข้อมูลสัญญา")
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then Call stbDetail.AddMenu("ข้อมูลค่าเช่า")
   Call stbDetail.AddMenu("ข้อมูลทะเบียน")
   Call stbDetail.AddMenu("ข้อมูลกรมธรรม์")
   Call stbDetail.AddMenu("ข้อมูลปรับปรุงสภาพ")
  
   stbDetail.DrawImage
   fraMain.BackColor = COLOR_TAB_PANEL
   fraAdd_Cus.BackColor = COLOR_TAB_PANEL
   fraPro_Car.BackColor = COLOR_TAB_PANEL

   fraRate_Rent.BackColor = COLOR_TAB_PANEL
   
   Frame2.BackColor = COLOR_TAB_PANEL
   Frame3.BackColor = COLOR_TAB_PANEL
   fraMachineDetail.BackColor = COLOR_TAB_PANEL
   fraRate_Rent.BackColor = COLOR_TAB_PANEL
   frmTax.BackColor = COLOR_TAB_PANEL
   frmInsurancePolicy.BackColor = COLOR_TAB_PANEL
   fraUpgrade.BackColor = COLOR_TAB_PANEL
   
   fraEquipReplace.BackColor = COLOR_TAB_PANEL
      
   fraMain.Width = 11400
   fraAdd_Cus.Width = 11400
   fraPro_Car.Width = 11400
   fraRate_Rent.Width = 11400
   fraMachineDetail.Width = 11400
   frmTax.Width = 11400
   fraUpgrade.Width = 11400
   
   frmInsurancePolicy.Width = 11400
   fraMain.left = 120
   fraMain.Top = 3330
   fraMain.Height = 3135

   fraUpgrade.left = 0
   fraUpgrade.Top = 0
   fraUpgrade.Height = 3135
   
   fraMachineDetail.left = 0
   fraMachineDetail.Top = 0
   fraMachineDetail.Height = 3135
   fraEquipReplace.Top = 0
   fraEquipReplace.left = 0
   
   frmTax.left = 0
   frmTax.Top = 0
   frmTax.Height = 3135
   
   frmInsurancePolicy.left = 0
   frmInsurancePolicy.Top = 0
   frmInsurancePolicy.Height = 3135
   
   fraAdd_Cus.left = 0
   fraAdd_Cus.Top = 0
   fraAdd_Cus.Height = 3135
   
   fraPro_Car.left = 0
   fraPro_Car.Top = 0
   fraPro_Car.Height = 3135

   fraRate_Rent.left = 0
   fraRate_Rent.Top = 0
   fraRate_Rent.Height = 3135

   fraMachineDetail.Visible = True
   'Call stbDetail_Click(0)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   Err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub ClearEquipForAdd()
On Error GoTo ErrHandle

   Dim tmp As myData_
   EQUIP = tmp
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearEquipForAdd")
   Err.Raise gErrhandler.LastErrNo, "ClearEquipForAdd", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
   On Error GoTo ErrHandle

   Dim obj As control

   Call ClearField_Except_MskDoh
   mskDoh_id.Text = ClearMskEd(mskDoh_id)
   mCheckMskDoh = ""
 
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_Except_MskDoh()
   On Error GoTo ErrHandle

   Dim obj As control
   mLock.UnlockUI
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      If (TypeOf obj Is CheckBox) Then
         obj.value = vbUnchecked
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
         If obj.Style = vbComboDropdown Then
            obj.Text = ""
         End If
         '
      End If
      If TypeOf obj Is MaskEdBox And obj.name <> mskDoh_id.name Then
         obj.Text = ClearMskEd(obj)
      End If
      
   Next obj
   Call MyOptionClick
'   cboSetType.Text = ""
'   cboObtainEquip.Text = ""
   mEQ_CON_ID = ""
   mREG_TYPE_ID = ""
   mREG_TYPE_NAME = ""
   mORG_ID = ""
   mDoh_ID = ""
   mENGINE_NUM = ""
   mLICENSE_PRV_ID = ""
   mPRV_NAME = ""
   mCheckProvince_Old = ""
   mIMAGE_ID = ""
   mIMAGE_ID_OLD = ""
   mIMAGE_TYPE = ""
   mIMAGE_POSITION = ""
   mRENT_GROUP_CODE = "": mRENT_GROUP_NAME = ""
   mRENT_COND_NAME = ""
   mRENT_COND_CODE = ""
   
   mInsurLawFileName = ""
   mInsurClsFileName = ""
   mRegisterFileName = ""
   mGpsFileName = ""
   
   mInsurLawFileId = ""
   mInsurClsFileId = ""
   mRegisterFileId = ""
   mGpsFileId = ""
   
   mOldInsurLawFileId = ""
   mOldInsurClsFileId = ""
   mOldRegisterFileId = ""
   'mOldGpsFileId = ""
   
   mInsurLawFilePath = ""
   mInsurClsFilePath = ""
   mRegisterFilePath = ""
   mGpsFilePath = ""
   
   mInsurClsFilemode = fInitial
   mInsurLawFilemode = fInitial
   mRegisterFilemode = fInitial
   mGpsFilemode = fInitial
   
   lblInsurClsFileStatus.Caption = "ไม่มีไฟล์กรมธรรม์"
   lblInsurLawFileStatus.Caption = "ไม่มีไฟล์กรมธรรม์"
   lblRegisterFileStatus.Caption = "ไม่มีไฟล์ใบคู่มือจดทะเบียนรถ"
   lblGpsFileStatus.Caption = "ไม่มีไฟล์หนังสือรับรองการติดตั้ง GPS"
   cmdInsurLaw.Caption = "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
   cmdInsurCls.Caption = "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
   cmdFileRegister.Caption = "เพิ่ม/แก้ไข ไฟล์ใบคู่มือจดทะเบียนรถ"
   cmdFileGps.Caption = "เพิ่ม/แก้ไข ไฟล์หนังสือรับรองการติดตั้ง GPS"
   Call ClearGrid
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_Except_MskDoh")
   Err.Raise gErrhandler.LastErrNo, "ClearField_Except_MskDoh", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_For_AddContinue()
   On Error GoTo ErrHandle

   Dim obj As control
   
   mInsurLawFileName = ""
   mInsurClsFileName = ""
   mRegisterFileName = ""
   mGpsFileName = ""
   
   mInsurLawFileId = ""
   mInsurClsFileId = ""
   mRegisterFileId = ""
   mGpsFileId = ""
   
   mOldInsurLawFileId = ""
   mOldInsurClsFileId = ""
   mOldRegisterFileId = ""
   'mOldGpsFileId = ""
   
   mInsurLawFilePath = ""
   mInsurClsFilePath = ""
   mRegisterFilePath = ""
   mGpsFilePath = ""
   
   mInsurClsFilemode = fInitial
   mInsurLawFilemode = fInitial
   mRegisterFilemode = fInitial
   mGpsFilemode = fInitial
   
   lblInsurClsFileStatus.Caption = "ไม่มีไฟล์กรมธรรม์"
   lblInsurLawFileStatus.Caption = "ไม่มีไฟล์กรมธรรม์"
   lblRegisterFileStatus.Caption = "ไม่มีไฟล์ใบคู่มือจดทะเบียนรถ"
   lblGpsFileStatus.Caption = "ไม่มีไฟล์หนังสือรับรองการติดตั้ง GPS"
   cmdInsurLaw.Caption = "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
   cmdInsurCls.Caption = "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
   cmdFileRegister.Caption = "เพิ่ม/แก้ไข ไฟล์ใบคู่มือจดทะเบียนรถ"
   cmdFileGps.Caption = "เพิ่ม/แก้ไข ไฟล์หนังสือรับรองการติดตั้ง GPS"
   Call ClearGrid
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_For_AddContinue")
   Err.Raise gErrhandler.LastErrNo, "ClearField_For_AddContinue", gErrhandler.LastErrMsg
End Sub

Private Sub ClearFieldNonCleartxtCon_no()
   On Error GoTo ErrHandle

   Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name = txtCon_no.name Or obj.name = txtRent_id.name Or _
            obj.name = txtOrg_name.name Or obj.name = txtRent_name.name Then
            obj.tag = ""
         Else
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next obj
   
   mEQ_CON_ID = ""
   mORG_ID = ""
   mIMAGE_ID = ""
   mIMAGE_ID_OLD = ""
   mIMAGE_TYPE = ""
   mIMAGE_POSITION = ""
   mCheckProvince_Old = ""
   cmdEng_Make.enabled = False
   cmdDoh_no.enabled = False
   mRENT_GROUP_CODE = "": mRENT_GROUP_NAME = ""
   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus
   bHaveCon = False
   

   cmdEng_Make.enabled = False
   cmdDoh_no.enabled = False
   cmdImg.Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonCleartxtCon_no")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldNonCleartxtCon_no", gErrhandler.LastErrMsg
End Sub

Private Function IsLocked(obj As control) As Boolean
   On Error GoTo ErrHandle

   IsLocked = False
   
   If obj.name = txtCon_no.name Or obj.name = txtRent_id.name _
      Or obj.name = txtPosition_car.name Or obj.name = txtNum_motor.name _
      Or obj.name = txtPosition_motor.name Or obj.name = txtCar_id.name _
      Or obj.name = txtCar_Colour.name _
      Or obj.name = txtCar_Colour.name Or obj.name = txtHorsePower.name _
      Or obj.name = txtModel_Motor.name Or obj.name = txtEnMake_id.name _
      Or obj.name = txtAuditYearRemark.name Or obj.name = txtAuditBetweenRemark.name _
      Or obj.name = txtInsurLawNo.name Or obj.name = txtInsurClsNo.name _
      Or obj.name = txtInsurLawPrice.name Or obj.name = txtInsurClsPrice.name _
      Or obj.name = txtInsurLawCop.name Or obj.name = txtInsurClsCop.name _
      Or obj.name = txtRemark.name Or obj.name = txtNum_car.name _
      Or obj.name = txtNum_motor_first.name Or obj.name = txtCapacity.name Then
      IsLocked = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsLocked")
   Err.Raise gErrhandler.LastErrNo, "IsLocked", gErrhandler.LastErrMsg
End Function

Private Sub SetButton(p_iActMode As Enum_ScrMode)
   On Error GoTo ErrHandle

   Dim obj As control

   Select Case p_iActMode
      Case initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.ForeColor = &H0&
               If IsLocked(obj) Then
                  obj.Locked = True
               End If
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = False
               obj.listindex = -1
            End If
            If TypeOf obj Is OptionButton Then
               obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
            
            If TypeOf obj Is OptionButton And (obj.name = optInsurCls1.name Or _
               obj.name = optInsurCls2.name Or _
               obj.name = optInsurCls3.name Or _
               obj.name = optInsurCls4.name) Then
               obj.enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
            
               If obj.name = mskDoh_id.name And obj.Text = ClearMskEd(obj) Then
                  obj.enabled = True
               Else
                  obj.enabled = False
               End If
               If obj.name <> mskDoh_id.name Then
                  obj.Text = ClearMskEd(obj)
               End If
            End If
         Next obj

         cmdDoh_id.enabled = cBoolTag(cmdDoh_id.tag)
         txtCon_no.enabled = False
         cmdCon_no.enabled = False

         cmdEng_Make.enabled = False
         cmdDoh_no.enabled = False
         cmdOrg_id.enabled = False
         cmdInsurLawCop.enabled = False
         cmdInsurClsCop.enabled = False
         cmdInsurLaw.enabled = False
         cmdInsurCls.enabled = False
         cmdFileRegister.enabled = False
         cmdFileGps.enabled = False
         mskDohNo.enabled = False
         cmdDoh_no.enabled = False
         txtReplDohYear.enabled = False
         If Not mCheckFromLoad Then: Call MyOptionClick
         fraSelect.enabled = False
         opt1.enabled = False
         opt2.enabled = False
         cmdDohNoFrom.enabled = False
         cmdImg.Visible = False
         cmdImport.Visible = True
         cmdExport.Visible = True
         
         chkStop.enabled = False
         cmdStopDate.enabled = False
         mskStopDate.enabled = False
         cmdPrintPolicy.enabled = cmdPrint.enabled
         
         lblRegisterFileStatus.enabled = True
         lblGpsFileStatus.enabled = True
         lblInsurLawFileStatus.enabled = True
         lblInsurClsFileStatus.enabled = True
         
      Case Add
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.ForeColor = &H0&
               If IsLocked(obj) Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is ComboBox Then
               obj.listindex = -1
               If obj.name <> cboReason.name Then obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is OptionButton And obj.name <> opt1.name And obj.name <> opt2.name Then
               obj.enabled = True
            End If
            If TypeOf obj Is OptionButton And (obj.name = optInsurCls1.name Or _
               obj.name = optInsurCls2.name Or _
               obj.name = optInsurCls3.name Or _
               obj.name = optInsurCls4.name) Then
               obj.enabled = True
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.name = mskDoh_id.name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     obj.Text = mConstMachineFormat14
                  Else ' นอกเงินทุน
                     obj.Text = mConstMachineFormat13
                  End If
               ElseIf obj.name = MskOrg_id.name Then
                  obj.enabled = True
                  obj.Text = gConstOrgFormat
               ElseIf obj.name = "mskDate" Then
                  obj.Text = gConstMskDate
                  obj.enabled = True
                  cmdDate(obj.Index).enabled = True
               End If
            End If
         Next obj
         Call MyOptionClick
         fraSelect.enabled = True
         opt1.enabled = cBoolTag(opt1.tag)
         opt2.enabled = cBoolTag(opt2.tag)
         
         cmdDoh_id.enabled = False
         txtCon_no.enabled = True
         cmdCon_no.enabled = True

         cmdEng_Make.enabled = False
         cmdDoh_no.enabled = False
         cmdOrg_id.enabled = True
         cmdInsurLawCop.enabled = True
         cmdInsurClsCop.enabled = True
         cmdInsurLaw.enabled = True And cBoolTag(cmdInsurLaw.tag)
         cmdInsurCls.enabled = True And cBoolTag(cmdInsurCls.tag)
         cmdFileRegister.enabled = True And cBoolTag(cmdFileRegister.tag)
         cmdFileGps.enabled = True And cBoolTag(cmdFileGps.tag)
         cmdImg.enabled = True
         cmdImport.Visible = False
         cmdExport.Visible = False
         
         txtNum_motor_first.enabled = False
    
         txtEnMake_id.Locked = True

         cmdEng_Make.enabled = False
         cmdDoh_no.enabled = False
         cmdImg.Visible = False
         chkStop.enabled = False
         chkStop.value = Unchecked
         cmdStopDate.enabled = False
         mskStopDate.enabled = False
         mskStopDate.Text = gConstMskDate
         mskDispDate.Text = gConstMskDate
         cmdPrintPolicy.enabled = cmdPrint.enabled
         
         lblRegisterFileStatus.enabled = False
         lblGpsFileStatus.enabled = False
         lblInsurLawFileStatus.enabled = False
         lblInsurClsFileStatus.enabled = False
         
      Case edit
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.name = txtCon_no.name Then
                  obj.Locked = True
                  obj.ForeColor = &H808080
               End If
               If IsLocked(obj) Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is OptionButton And obj.name <> opt1.name And obj.name <> opt2.name Then
               obj.enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboBox Then
               If obj.name <> cboReason.name Then obj.enabled = True
            End If
            If TypeOf obj Is OptionButton Then
               obj.enabled = True
            End If
            If TypeOf obj Is OptionButton And (obj.name = optInsurCls1.name Or _
               obj.name = optInsurCls2.name Or _
               obj.name = optInsurCls3.name Or _
               obj.name = optInsurCls4.name) Then
               obj.enabled = True
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.name = mskDoh_id.name Then
                  obj.enabled = False
               ElseIf obj.name = MskOrg_id.name Then
                  obj.enabled = False
               ElseIf obj.name = "mskDate" Then
                  obj.enabled = True
                  cmdDate(obj.Index).enabled = True
               End If
            End If
         Next obj

         cmdDoh_id.enabled = False
         txtCon_no.enabled = False
         cmdCon_no.enabled = False

         cmdEng_Make.enabled = True
         cmdOrg_id.enabled = False
         fraSelect.enabled = False
         opt1.enabled = False
         opt2.enabled = False
         cmdInsurLawCop.enabled = True
         cmdInsurClsCop.enabled = True
         cmdInsurLaw.enabled = True And cBoolTag(cmdInsurLaw.tag)
         cmdInsurCls.enabled = True And cBoolTag(cmdInsurCls.tag)
         cmdFileRegister.enabled = True And cBoolTag(cmdFileRegister.tag)
         cmdFileGps.enabled = True And cBoolTag(cmdFileGps.tag)
         cmdImport.Visible = False
         cmdExport.Visible = False
         
         txtNum_motor_first.enabled = True
         
         If val(chkOldDoh.value) <> 0 Then
            mskDohNoFrom.enabled = True
            cmdDohNoFrom.enabled = True
         End If
         
         If mskDate(CD_REG_EXP_DATE).Text <> gConstMskDate Then
            If ValidateDateFromTo(mskDate(CD_REG_EXP_DATE).Text, currDate, "", "", False, False) Then
               cboReason.enabled = True
            Else
               cboReason.enabled = False
            End If
         End If
         
         Select Case EQUIP.flagObtainEquip
            Case "I": cboObtainEquip.Text = CBO_OBTAIN_I
            Case "U": cboObtainEquip.Text = CBO_OBTAIN_U
               mskDohNo.enabled = True
               cmdDoh_no.enabled = True
               txtReplDohYear.enabled = True
               txtReplDohYear.Locked = False
         End Select

         cmdImg.Visible = True
         
         If mskDispDate.Text <> gConstMskDate Then
            chkStop.enabled = True
            
            If chkStop.value = checked Then
               mskStopDate.enabled = True
               cmdStopDate.enabled = True
            Else
               mskStopDate.enabled = False
               cmdStopDate.enabled = False
            End If
         End If
         cmdPrintPolicy.enabled = cmdPrint.enabled
         
         lblRegisterFileStatus.enabled = False
         lblGpsFileStatus.enabled = False
         lblInsurLawFileStatus.enabled = False
         lblInsurClsFileStatus.enabled = False
         
      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If IsLocked(obj) Then
                  obj.Locked = True
               End If
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is OptionButton And obj.name <> opt1.name And obj.name <> opt2.name Then
               obj.enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is OptionButton Then
               obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is OptionButton And (obj.name = optInsurCls1.name Or _
               obj.name = optInsurCls2.name Or _
               obj.name = optInsurCls3.name Or _
               obj.name = optInsurCls4.name) Then
               obj.enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.name = mskDoh_id.name Then
                  obj.enabled = True
               ElseIf obj.name = MskOrg_id.name Then
                  obj.enabled = False
               ElseIf obj.name = "mskDate" Then
                  obj.enabled = False
                  cmdDate(obj.Index).enabled = False
               End If
            End If
         Next obj

         cmdDoh_id.enabled = cBoolTag(cmdDoh_id.tag)
         txtCon_no.enabled = False
         cmdCon_no.enabled = False

         cmdEng_Make.enabled = False
         cmdOrg_id.enabled = False
         cmdDoh_no.enabled = False
         If Not mCheckFromLoad Then: Call MyOptionClick
         fraSelect.enabled = False
         opt1.enabled = False
         opt2.enabled = False
         
         mskDohNoFrom.enabled = False
         cmdDohNoFrom.enabled = False
         cmdInsurLawCop.enabled = False
         cmdInsurClsCop.enabled = False
         cmdInsurLaw.enabled = False
         cmdInsurCls.enabled = False
         cmdFileRegister.enabled = False
         cmdFileGps.enabled = False
         cmdImg.Visible = True
         cmdImport.Visible = True
         cmdExport.Visible = True
         chkStop.enabled = False
         cmdStopDate.enabled = False
         mskStopDate.enabled = False
         cmdPrintPolicy.enabled = cmdPrint.enabled
         
         lblRegisterFileStatus.enabled = True
         lblGpsFileStatus.enabled = True
         lblInsurLawFileStatus.enabled = True
         lblInsurClsFileStatus.enabled = True
         
   End Select

   txtVendor_add.Locked = True
   txtDealer_add.Locked = True
   mskDate(CD_DOC_DATE).enabled = False
   cmdDate(CD_DOC_DATE).enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Property Get sForm() As String
   On Error GoTo ErrHandle

   sForm = msForm
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_sForm")
   Err.Raise gErrhandler.LastErrNo, "PropGet_sForm", gErrhandler.LastErrMsg
End Property

Private Sub txtCar_id_Change()
   On Error GoTo ErrHandle

   If Trim$(txtCar_id.Text) = "" Then
      cboProvince.enabled = False
   Else
      cboProvince.enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCar_id_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCar_id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCar_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCon_no_Change()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If iMode <> Add Then GoTo BEFORE_EXIT
   Call ClearFieldNonCleartxtCon_no
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCon_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCon_no_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode <> 13 Then GoTo BEFORE_EXIT
   
   If Trim$(txtCon_no.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not LoadDataCon_no Then Call ClearFieldNonCleartxtCon_no: GoTo BEFORE_EXIT
   txtEnMake_id.Locked = False
   cmdEng_Make.enabled = True
   cmdDoh_no.enabled = True
   If cboObtainEquip.Text = CBO_OBTAIN_U Then
      mskDohNo.enabled = True
      cmdDoh_no.enabled = True
      txtReplDohYear.enabled = True
      txtReplDohYear.Locked = False
   Else
      mskDohNo.enabled = False
      cmdDoh_no.enabled = False
      txtReplDohYear.Locked = True
   End If
   
   cmdImg.Visible = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCon_no_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEnMake_id_Change()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtEnMake_name.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEnMake_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEnMake_id_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMake_id)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEnMake_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEnMake_id_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
 
   If txtMake_id.Text = "" Then GoTo BEFORE_EXIT
   
   If KeyCode = 13 Then
      If Not ValidateMark_Moter_id Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEnMake_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateMark_Moter_id() As Boolean
   On Error GoTo ErrHandle

   Dim sName As String
   ValidateMark_Moter_id = False

   If txtEnMake_id.Locked = True Then ValidateMark_Moter_id = True: GoTo BEFORE_EXIT

   If Trim$(txtEnMake_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label9.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEnMake_id.enabled Then txtEnMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtEnMake_id.Text) Or Len(Trim$(txtEnMake_id.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label9.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEnMake_id.enabled Then txtEnMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not LoadDataMake_id(txtEnMake_id.Text, Label28.Caption, sName) Then
      mLock.UnlockUI
      If txtEnMake_id.enabled Then txtEnMake_id.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtEnMake_name.Text = sName
   End If

   ValidateMark_Moter_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMark_Moter_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMark_Moter_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataMake_id(ByRef sModel As String, ByRef sLabel As String, ByRef sName As String) As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sChek As String
   Dim sBrandId As String

   LoadDataMake_id = False

   sBrandId = Trim$(sModel)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , sLabel) Then GoTo BEFORE_EXIT

   'Output Data
   If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูล" & sLabel & "ไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูล" & sLabel & "เป็นสถานะยกเลิกใช้งาน" _
         , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      sName = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   End If

   LoadDataMake_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMake_id", gErrhandler.LastErrMsg
End Function

Private Sub txtInsurClsCop_Change()
   On Error GoTo ErrHandle

   mINSUR_CLS_COP_CODE = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInsurClsCop_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInsurLawCop_Change()
   On Error GoTo ErrHandle

   mINSUR_LAW_COP_CODE = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInsurLawCop_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNum_car_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtNum_car)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNum_car_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCon_no_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCon_no)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCon_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNum_motor_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtNum_motor)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNum_motor_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_car_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPosition_car)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_car_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_motor_GotFocus()
   On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPosition_motor)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_motor_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function LoadDataCon_no() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim mArray As CgrdArray
   Dim sCon_no As String
   Dim sTypeMoney As String
   Dim sMonth As String
   Dim sOk As String
   Dim i  As Long
   Dim lRows As Long
   Dim lCols As Long
   Dim bEOF As Boolean
   Dim strTmp As String

   LoadDataCon_no = False

   sCon_no = Trim$(txtCon_no.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", sCon_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_ID", mEQ_CON_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_GetEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   '  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label41.Caption) Then GoTo BEFORE_EXIT

   'Output Data
      
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label10.Caption) Then GoTo BEFORE_EXIT
   
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Rowcount = val(sData)
   ReDim equipCon(0 To Rowcount) As EquipConType
   
   Set mArray = New CgrdArray
   Call mArray.init(CONST_GRID_COL_COUNT)
   ReDim pData(CONST_GRID_COL_COUNT - 1) As String
   EQ_INDEX = 0
   For lRows = 0 To Rowcount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      equipCon(lRows).conId = GetParam(sData, lCols, bEOF)
      equipCon(lRows).conNo = GetParam(sData, lCols, bEOF)
      equipCon(lRows).partReqNo = GetParam(sData, lCols, bEOF)
      equipCon(lRows).partReqDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).receiptDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).budgetEqType = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqMoneyTypeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).refTypeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).ecoLifeMof = GetParam(sData, lCols, bEOF)
      equipCon(lRows).ecoLifeDoh = GetParam(sData, lCols, bEOF)
      equipCon(lRows).ecoLifeIn = GetParam(sData, lCols, bEOF)
      equipCon(lRows).taxmonth = GetParam(sData, lCols, bEOF)
      equipCon(lRows).licenseDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).warrantyEffDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).warrantyExpDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).warrantyMeter = GetParam(sData, lCols, bEOF)
      equipCon(lRows).pcCountry = GetParam(sData, lCols, bEOF)
      equipCon(lRows).EQTypeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqTypeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqMakeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqMakeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqCapCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqCapName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enTypeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enTypeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqModelCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqModelName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enMakeCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enMakeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).enModel = GetParam(sData, lCols, bEOF)
      equipCon(lRows).color = GetParam(sData, lCols, bEOF)
      equipCon(lRows).quanity = GetParam(sData, lCols, bEOF)
      equipCon(lRows).recQTY = GetParam(sData, lCols, bEOF)
      equipCon(lRows).COST = GetParam(sData, lCols, bEOF)
      equipCon(lRows).MFGYear = GetParam(sData, lCols, bEOF)
      equipCon(lRows).accessory = GetParam(sData, lCols, bEOF)
      equipCon(lRows).supDonName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).supDonAddr = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dealerName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dealerAddr = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dimWidth = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dimLength = GetParam(sData, lCols, bEOF)
      equipCon(lRows).dimHeight = GetParam(sData, lCols, bEOF)
      equipCon(lRows).weight = GetParam(sData, lCols, bEOF)
      equipCon(lRows).playLoad = GetParam(sData, lCols, bEOF)
      equipCon(lRows).grossWT = GetParam(sData, lCols, bEOF)
      equipCon(lRows).imageId = GetParam(sData, lCols, bEOF)
      equipCon(lRows).imageType = GetParam(sData, lCols, bEOF)
      equipCon(lRows).CreateUser = GetParam(sData, lCols, bEOF)
      equipCon(lRows).createDateTime = GetParam(sData, lCols, bEOF)
      equipCon(lRows).UpdateUser = GetParam(sData, lCols, bEOF)
      equipCon(lRows).updateDateTime = GetParam(sData, lCols, bEOF)
      equipCon(lRows).eqMoneyTypeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).refTypeName = GetParam(sData, lCols, bEOF)
      equipCon(lRows).docDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).receiptOrder = GetParam(sData, lCols, bEOF)
      equipCon(lRows).warrantyRemark = GetParam(sData, lCols, bEOF)
      equipCon(lRows).horsePower = GetParam(sData, lCols, bEOF)
      equipCon(lRows).lubWarrantyEffDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).lubWarrantyExpDate = GetParam(sData, lCols, bEOF)
      equipCon(lRows).lubWarrantyMeter = GetParam(sData, lCols, bEOF)
      equipCon(lRows).afterServiceRemark = GetParam(sData, lCols, bEOF)
      
      strTmp = GetParam(sData, lCols, bEOF)
      strTmp = GetParam(sData, lCols, bEOF)
      strTmp = GetParam(sData, lCols, bEOF)
      strTmp = GetParam(sData, lCols, bEOF)
      strTmp = GetParam(sData, lCols, bEOF)
      strTmp = GetParam(sData, lCols, bEOF)
      strTmp = GetParam(sData, lCols, bEOF)
      equipCon(lRows).EQGroupCode = GetParam(sData, lCols, bEOF)
      equipCon(lRows).EQGroupName = GetParam(sData, lCols, bEOF)
     
      pData(CONST_GRID_EQ_CON_NO) = equipCon(lRows).conNo
      pData(CONST_GRID_RECEIPT_DATE) = equipCon(lRows).receiptDate
      pData(CONST_GRID_EQ_TYPE_NAME) = equipCon(lRows).EQTypeCode & " : " & equipCon(lRows).eqTypeName
      pData(CONST_GRID_MAKE_NAME) = equipCon(lRows).eqMakeCode & " : " & equipCon(lRows).eqMakeName
      pData(CONST_GRID_MODEL_NAME) = equipCon(lRows).eqModelCode & " : " & equipCon(lRows).eqModelName
      pData(CONST_GRID_QUANTITY) = equipCon(lRows).quanity
      pData(CONST_GRID_EQ_CON_ID) = equipCon(lRows).conId
      Call mArray.Add(pData)
  
      If bEOF Then Exit For
   Next lRows
   
   If Rowcount > 1 Then
      Dim frm As frmEMSS102_2
      Set frm = New frmEMSS102_2
      Set frm.setMArray = mArray
      Load frm
      frm.Show vbModal, Me
      If frm.SelectCancel Then GoTo BEFORE_EXIT
      EQ_INDEX = frm.ConIndex - 1
   End If
         
   mEQ_CON_ID = equipCon(EQ_INDEX).conId ' รหัสสัญญา / หนังสืออนุมัติ
   'txtCon_no.Text = equipCon(EQ_INDEX).quanity
   txtReceiptOrder.Text = equipCon(EQ_INDEX).receiptOrder
   txtTypeMoney.Text = equipCon(EQ_INDEX).moneyTypeName 'ชื่อประเภทเงิน
   txtSave.Text = equipCon(EQ_INDEX).recQTY             ' จำนวนเครื่องจักรที่บันทึกไปแล้ว
   txtSaveAll.Text = equipCon(EQ_INDEX).quanity    ' จำนวนเครื่องจักร
   
   txtEnMake_id.Text = equipCon(EQ_INDEX).enMakeCode    ' รหัสเครื่องจักร
   txtEnMake_name.Text = equipCon(EQ_INDEX).enMakeName  ' ชื่อเครื่องจักร
   
   txtMake_id.Text = equipCon(EQ_INDEX).eqMakeCode      ' รหัสยี่ห้อเครื่องจักร
   txtMake_name.Text = equipCon(EQ_INDEX).eqMakeName   ' ชื่อยี่ห้อเครื่องจักร
   txtCap_id.Text = equipCon(EQ_INDEX).eqCapCode       ' รหัสสมรรถนะ
   txtCap_name.Text = equipCon(EQ_INDEX).eqCapName ' ชื่อสมรรถนะเครื่องจักร
   txtPower_id.Text = equipCon(EQ_INDEX).enTypeCode ' รหัสต้นกำลัง
   txtPower_name.Text = equipCon(EQ_INDEX).enTypeName   ' ชื่อเครื่องยนต์ต้นกำลัง
   txtModel_id.Text = equipCon(EQ_INDEX).eqModelCode     ' รหัสรุ่นเครื่องจักร
   txtModel_name.Text = equipCon(EQ_INDEX).eqModelName    ' ชื่อรุ่นเครื่องจักร
   txtEng_id.Text = equipCon(EQ_INDEX).EQTypeCode
   txtEng_name.Text = equipCon(EQ_INDEX).eqTypeName
   txtHorsePower.Text = equipCon(EQ_INDEX).horsePower
   '   txtCondition_no.Text = equipCon(EQ_INDEX).con
   sMonth = equipCon(EQ_INDEX).taxmonth

   If IsNumeric(sMonth) And val(sMonth) > 0 And val(sMonth) < 13 Then
      cboTax_Date.Text = LongMonthTH(sMonth)     ' งวดภาษี
   Else
      cboTax_Date.Text = ""
   End If
   
   txtReceipt_no.Text = equipCon(EQ_INDEX).partReqNo ' เลขที่ใบเบิก
   
   If (equipCon(EQ_INDEX).docDate) <> "" Then
      mskDate(CD_DOC_DATE).Text = ThaiDate(equipCon(EQ_INDEX).docDate)   ' วันที่จดทะเบียน
   Else
      mskDate(CD_DOC_DATE).Text = gConstMskDate
   End If

   If (equipCon(EQ_INDEX).licenseDate) <> "" Then
      mskDate(mCONST_LICENSE_DATE).Text = ThaiDate(equipCon(EQ_INDEX).licenseDate)   ' วันที่จดทะเบียน
   Else
      mskDate(mCONST_LICENSE_DATE).Text = gConstMskDate
   End If

   If EQUIP.lubWarrantyEffDate <> "" Then
      txtWARRANTY_EFF_DATE.Text = ThaiDate(EQUIP.lubWarrantyEffDate)   ' วันที่จดทะเบียน
   Else
      txtWARRANTY_EFF_DATE.Text = gConstMskDate
   End If
   
   If EQUIP.lubWarrantyExpDate <> "" Then
      txtWARRANTY_EXP_DATE.Text = ThaiDate(EQUIP.lubWarrantyExpDate)   ' วันที่จดทะเบียน
   Else
      txtWARRANTY_EXP_DATE.Text = gConstMskDate
   End If
   
   txtReceiptDate.Text = ThaiDate(equipCon(EQ_INDEX).receiptDate) 'วันตรวจรับ
   txtWarrantyEffDate.Text = ThaiDate(equipCon(EQ_INDEX).warrantyEffDate)   ' วันที่เริ่มการรับประกัน
   txtWarrantyExpDate.Text = ThaiDate(equipCon(EQ_INDEX).warrantyExpDate)   ' วันที่สิ้นสุดการรับประกัน
   txtRef_type.Text = equipCon(EQ_INDEX).refTypeName ' ชื่ออ้างอิงของประเภทเงิน
   txtCar_Detail.Text = equipCon(EQ_INDEX).accessory  ' อุปกรณ์ประจำเครื่องจักร
   txtVendor_name.Text = equipCon(EQ_INDEX).supDonName  ' ชื่อผู้ขาย / บริจาค
   txtVendor_add.Text = equipCon(EQ_INDEX).supDonAddr ' ที่อยู่ผู้ขาย / บริจาค
   txtDealer_name.Text = equipCon(EQ_INDEX).dealerName ' ชื่อตัวแทนจำหน่าย
   txtDealer_add.Text = equipCon(EQ_INDEX).dealerAddr   ' ที่อยู่ตัวแทนจำหน่าย
   
   txtTypeMoney.Text = equipCon(EQ_INDEX).eqMoneyTypeName
   ' = Equip.refTypeCode
   txtRef_type.Text = equipCon(EQ_INDEX).refTypeName
   txtWarrantyEffDate.Text = ThaiDate(equipCon(EQ_INDEX).warrantyEffDate)
   txtWarrantyExpDate.Text = ThaiDate(equipCon(EQ_INDEX).warrantyExpDate)
   If equipCon(EQ_INDEX).lubWarrantyEffDate <> "" Then txtWARRANTY_EFF_DATE.Text = ThaiDate(equipCon(EQ_INDEX).lubWarrantyEffDate)
   If equipCon(EQ_INDEX).lubWarrantyExpDate <> "" Then txtWARRANTY_EXP_DATE.Text = ThaiDate(equipCon(EQ_INDEX).lubWarrantyExpDate)
   txtLubWarrantyMeter.Text = equipCon(EQ_INDEX).lubWarrantyMeter
   txtAfterServiceRemark.Text = equipCon(EQ_INDEX).afterServiceRemark
   txtWarrentyRemark.Text = equipCon(EQ_INDEX).warrantyRemark
   
   txtEnMake_name.Text = equipCon(EQ_INDEX).enMakeName  ' ชื่อยี่ห้อเครื่องยนต์
   txtModel_Motor.Text = equipCon(EQ_INDEX).enModel  ' รุ่นเครื่องยนต์
   txtSize(0).Text = Format_Number(equipCon(EQ_INDEX).dimWidth, 0, True)    '   ขนาดตัวเครื่องจักร กว้าง
   txtSize(1).Text = Format_Number(equipCon(EQ_INDEX).dimLength, 0, True) '  ขนาดตัวเครื่องจักร ยาว
   txtSize(2).Text = Format_Number(equipCon(EQ_INDEX).dimHeight, 0, True) '  ขนาดตัวเครื่องจักร สูง
   txtWidth_car(0).Text = Format_Number(equipCon(EQ_INDEX).weight, 0, True) '   น้ำหนักเครื่องจักร (กก.)
   txtWidth_car(1).Text = Format_Number(equipCon(EQ_INDEX).playLoad, 0, True)      '   น้ำหนักบรรทุก (กก.)
   txtWidth_total_car.Text = Format_Number(equipCon(EQ_INDEX).grossWT, 0, True) ' น้ำหนักรวม (กก.)

   txtCar_Colour.Text = equipCon(EQ_INDEX).color
   mIMAGE_ID = ""
   mIMAGE_ID_OLD = ""
   mIMAGE_TYPE = ""

   mIMAGE_ID = equipCon(EQ_INDEX).imageId
   mIMAGE_ID_OLD = mIMAGE_ID
   mIMAGE_TYPE = equipCon(EQ_INDEX).imageType

   txtYear_Produce.Text = equipCon(EQ_INDEX).MFGYear ' ปีค.ศ.ที่ผลิต
   txtCountry_Produce.Text = equipCon(EQ_INDEX).pcCountry  ' ประเทศที่ผลิต
'   รอ  Service โยนออกมา
   txtOld_Doh.Text = equipCon(EQ_INDEX).ecoLifeIn
   txtOld.Text = equipCon(EQ_INDEX).ecoLifeMof
   txtRent_id.Text = equipCon(EQ_INDEX).EQGroupCode
   txtRent_name.Text = equipCon(EQ_INDEX).EQGroupName
     
   txtCon_no.tag = txtCon_no.Text
   LoadDataCon_no = True
   bHaveCon = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCon_no")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCon_no", gErrhandler.LastErrMsg
End Function

Private Function ValidateMskDoh_id() As Boolean
   On Error GoTo ErrHandle

   ValidateMskDoh_id = False
   
   If Not Validate_MskDoh_id(mskDoh_id, True, Label2.Caption) Then
      mLock.UnlockUI
      If mskDoh_id.enabled Then If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidateMskDoh_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMskDoh_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataOrg() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   LoadDataOrg = False

   sDataOrg = Format_Org(MskOrg_id.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label9.Caption) Then mORG_ID = "": GoTo BEFORE_EXIT

   'Output Data
   mORG_ID = ""
   mORG_ID = gSaSc.SASDGetValue(rcode, "ORG_ID")
   txtOrg_name.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function LoadDataMskDoh_id() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sCoh_no As String
   Dim sTypeMoney As String
   Dim sOk As String
   Dim sCar_id As String
   Dim sProvince As String
   Dim sMonth As String
   Dim i As Long
   Dim lRows As Long
   Dim lCols As Long
   Dim bEOF As Boolean
   Dim sAgeStepNO As String
   Dim rateData() As String
   Dim tmpGroup As String

   LoadDataMskDoh_id = False
   mInsurLawFileName = ""
   mInsurClsFileName = ""
   mRegisterFileName = ""
   sCoh_no = Trim$(Format_DohId(Trim$(mskDoh_id.Text), False))
   sCoh_no = Mid(sCoh_no, 1, 2) & Mid(sCoh_no, 8)
   
   EQ_INDEX = 0
   EQ_COUNT = 0

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sCoh_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
 
   If Not CallService(gSaSc, "E1_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label2.Caption) Then GoTo BEFORE_EXIT
   Call ClearField_Except_MskDoh
   'Output Data
   mCheckProvince_Old = ""

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Rowcount = val(sData)

   ReDim Overhaul(0 To Rowcount) As GridOverhaulType

   For i = 0 To Rowcount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      Overhaul(i).Overhaul = GetParam(sData, lCols, bEOF)
      Overhaul(i).usableDate = GetParam(sData, lCols, bEOF)
      Overhaul(i).overhaulCost = GetParam(sData, lCols, bEOF)
      Overhaul(i).increaseAge = GetParam(sData, lCols, bEOF)
      If bEOF Then Exit For
   Next i
   
   Call LoadDataOverhaul

   sAgeStepNO = SASDGetValue(gSaSc, rcode, "AGE_STEP_NO")
   sData = SASDGetValue(gSaSc, rcode, "ROWS2")
   Rowcount = val(sData)
      
   mArray2.Clear
   For i = 0 To Rowcount - 1
      ReDim rateData(0 To CONST_COL_COUNT - 1)
      rateData(CONST_RENT_TYPE_NAME) = SASDGetValue(gSaSc, rcode, "RENT_TYPE_NAME_I[" & i & "]")
      rateData(CONST_RATE_DOC_NO) = SASDGetValue(gSaSc, rcode, "RATE_DOC_NO_I[" & i & "]")
      rateData(CONST_RATE_TYPE_NAME) = SASDGetValue(gSaSc, rcode, "RATE_TYPE_NAME_I[" & i & "]")
      rateData(CONST_MONTH_RATE_STEP) = Format_Number(SASDGetValue(gSaSc, rcode, "MONTH_RATE_STEP_I[" & i & "]"), 0, False)
      rateData(CONST_RATE_CURR_STEP_NO) = sAgeStepNO
      rateData(CONST_RATE_CURR_AMT) = Format_Number(SASDGetValue(gSaSc, rcode, "RATE_CURR_AMT_I[" & i & "]"))
      rateData(CONST_RATE01_AMT) = Format_Number(SASDGetValue(gSaSc, rcode, "RATE01_AMT_I[" & i & "]"))
      rateData(CONST_RATE02_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE02_AMT_I[" & i & "]"))
      rateData(CONST_RATE03_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE03_AMT_I[" & i & "]"))
      rateData(CONST_RATE04_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE04_AMT_I[" & i & "]"))
      rateData(CONST_RATE05_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE05_AMT_I[" & i & "]"))
      rateData(CONST_RATE06_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE06_AMT_I[" & i & "]"))
      rateData(CONST_RATE07_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE07_AMT_I[" & i & "]"))
      rateData(CONST_RATE08_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE08_AMT_I[" & i & "]"))
      rateData(CONST_RATE09_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE09_AMT_I[" & i & "]"))
      rateData(CONST_RATE10_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE10_AMT_I[" & i & "]"))
      rateData(CONST_RATE11_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE11_AMT_I[" & i & "]"))
      rateData(CONST_RATE12_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE12_AMT_I[" & i & "]"))
      rateData(CONST_RATE13_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE13_AMT_I[" & i & "]"))
      rateData(CONST_RATE14_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE14_AMT_I[" & i & "]"))
      rateData(CONST_RATE15_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE15_AMT_I[" & i & "]"))
      rateData(CONST_RATE16_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE16_AMT_I[" & i & "]"))
      rateData(CONST_RATE17_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE17_AMT_I[" & i & "]"))
      rateData(CONST_RATE18_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE18_AMT_I[" & i & "]"))
      rateData(CONST_RATE19_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE19_AMT_I[" & i & "]"))
      rateData(CONST_RATE20_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE20_AMT_I[" & i & "]"))
      mArray2.Add rateData
      
   Next i
   
   mGridEX2.Rebind
   sData = SASDGetValue(gSaSc, rcode, "ROWS3")
   Rowcount = val(sData)
   
   mArray.Clear
   For i = 0 To Rowcount - 1
      ReDim rateData(0 To CONST_COL_COUNT - 1)
      rateData(CONST_RENT_TYPE_NAME) = SASDGetValue(gSaSc, rcode, "RENT_TYPE_NAME_O[" & i & "]")
      rateData(CONST_RATE_DOC_NO) = SASDGetValue(gSaSc, rcode, "RATE_DOC_NO_O[" & i & "]")
      rateData(CONST_RATE_TYPE_NAME) = SASDGetValue(gSaSc, rcode, "RATE_TYPE_NAME_O[" & i & "]")
      rateData(CONST_MONTH_RATE_STEP) = Format_Number(SASDGetValue(gSaSc, rcode, "MONTH_RATE_STEP_O[" & i & "]"), 0, False)
      rateData(CONST_RATE_CURR_STEP_NO) = sAgeStepNO
      rateData(CONST_RATE_CURR_AMT) = Format_Number(SASDGetValue(gSaSc, rcode, "RATE_CURR_AMT_O[" & i & "]"))
      rateData(CONST_RATE01_AMT) = Format_Number(SASDGetValue(gSaSc, rcode, "RATE01_AMT_O[" & i & "]"))
      rateData(CONST_RATE02_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE02_AMT_O[" & i & "]"))
      rateData(CONST_RATE03_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE03_AMT_O[" & i & "]"))
      rateData(CONST_RATE04_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE04_AMT_O[" & i & "]"))
      rateData(CONST_RATE05_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE05_AMT_O[" & i & "]"))
      rateData(CONST_RATE06_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE06_AMT_O[" & i & "]"))
      rateData(CONST_RATE07_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE07_AMT_O[" & i & "]"))
      rateData(CONST_RATE08_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE08_AMT_O[" & i & "]"))
      rateData(CONST_RATE09_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE09_AMT_O[" & i & "]"))
      rateData(CONST_RATE10_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE10_AMT_O[" & i & "]"))
      rateData(CONST_RATE11_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE11_AMT_O[" & i & "]"))
      rateData(CONST_RATE12_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE12_AMT_O[" & i & "]"))
      rateData(CONST_RATE13_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE13_AMT_O[" & i & "]"))
      rateData(CONST_RATE14_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE14_AMT_O[" & i & "]"))
      rateData(CONST_RATE15_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE15_AMT_O[" & i & "]"))
      rateData(CONST_RATE16_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE16_AMT_O[" & i & "]"))
      rateData(CONST_RATE17_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE17_AMT_O[" & i & "]"))
      rateData(CONST_RATE18_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE18_AMT_O[" & i & "]"))
      rateData(CONST_RATE19_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE19_AMT_O[" & i & "]"))
      rateData(CONST_RATE20_AMT) = FormatNumberEx(SASDGetValue(gSaSc, rcode, "RATE20_AMT_O[" & i & "]"))
      mArray.Add rateData
   Next i
   
   mGridEX.Rebind
   
   Dim tmp As myData_
   EQUIP = tmp

   mDoh_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
   
   EQUIP.DOHID = mDoh_ID
   EQUIP.color = SASDGetValue(gSaSc, rcode, "COLOR")
   EQUIP.enMakeCode = SASDGetValue(gSaSc, rcode, "EN_MAKE_CODE")
   EQUIP.eqConNo = SASDGetValue(gSaSc, rcode, "EQ_CON_NO")
   EQUIP.docDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   EQUIP.receiptOrder = SASDGetValue(gSaSc, rcode, "RECEIPT_ORDER")
   EQUIP.eqStatusName = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   EQUIP.eqSetTypeCode = SASDGetValue(gSaSc, rcode, "EQ_SET_TYPE_CODE")
   EQUIP.eqSetTypeName = SASDGetValue(gSaSc, rcode, "EQ_SET_TYPE_NAME")
   EQUIP.flagObtainEquip = SASDGetValue(gSaSc, rcode, "FLAG_OBTAIN_EQUIP")
   EQUIP.replDohNo = SASDGetValue(gSaSc, rcode, "REPL_DOH_NO")
   EQUIP.replDohYear = SASDGetValue(gSaSc, rcode, "REPL_DOH_YEAR")
   EQUIP.horsePower = SASDGetValue(gSaSc, rcode, "HORSE_POWER")
   EQUIP.prvCode = SASDGetValue(gSaSc, rcode, "PRV_CODE")
   EQUIP.PrvName = SASDGetValue(gSaSc, rcode, "PRV_NAME")
   EQUIP.dimWidth = SASDGetValue(gSaSc, rcode, "DIM_WIDTH")
   EQUIP.dimLength = SASDGetValue(gSaSc, rcode, "DIM_LENGTH")
   EQUIP.dimHeight = SASDGetValue(gSaSc, rcode, "DIM_HEIGHT")
   EQUIP.weight = SASDGetValue(gSaSc, rcode, "WEIGHT")
   EQUIP.playLoad = SASDGetValue(gSaSc, rcode, "PLAY_LOAD")
   EQUIP.grossWT = SASDGetValue(gSaSc, rcode, "GROSS_WT")
   EQUIP.MFGYear = SASDGetValue(gSaSc, rcode, "MFG_YEAR")
   EQUIP.pcCountry = SASDGetValue(gSaSc, rcode, "PC_COUNTRY")
   EQUIP.accessory = SASDGetValue(gSaSc, rcode, "ACCESSORY")
   EQUIP.auditYearRemark = SASDGetValue(gSaSc, rcode, "AUDIT_YEAR_REMARK")
   EQUIP.auditBetweenRemark = SASDGetValue(gSaSc, rcode, "AUDIT_BETWEEN_REMARK")
   EQUIP.partRequestNo = SASDGetValue(gSaSc, rcode, "PART_REQUEST_NO")
   EQUIP.refTypeCode = SASDGetValue(gSaSc, rcode, "REF_TYPE_CODE")
   EQUIP.refTypeName = SASDGetValue(gSaSc, rcode, "REF_TYPE_NAME")
   EQUIP.warrantyEffDate = SASDGetValue(gSaSc, rcode, "WARRANTY_EFF_DATE")
   EQUIP.warrantyExpDate = SASDGetValue(gSaSc, rcode, "WARRANTY_EXP_DATE")
   EQUIP.lubWarrantyEffDate = SASDGetValue(gSaSc, rcode, "LUB_WARRANTY_EFF_DATE")
   EQUIP.lubWarrantyExpDate = SASDGetValue(gSaSc, rcode, "LUB_WARRANTY_EXP_DATE")
   EQUIP.lubWarrantyMeter = SASDGetValue(gSaSc, rcode, "LUB_WARRANTY_METER")
   EQUIP.afterServiceRemark = SASDGetValue(gSaSc, rcode, "AFTER_SERVICE_REMARK")
   EQUIP.warrantyRemark = SASDGetValue(gSaSc, rcode, "WARRANTY_REMARK")
   EQUIP.taxmonth = SASDGetValue(gSaSc, rcode, "TAX_MONTH")
   EQUIP.licenseDate = SASDGetValue(gSaSc, rcode, "LICENSE_DATE")
   EQUIP.regTypeId = SASDGetValue(gSaSc, rcode, "REG_TYPE_ID")
   EQUIP.regTypeCode = SASDGetValue(gSaSc, rcode, "REG_TYPE_CODE")
   EQUIP.regTypeName = SASDGetValue(gSaSc, rcode, "REG_TYPE_NAME")
  
   EQUIP.regStatus = SASDGetValue(gSaSc, rcode, "REG_STATUS")
   EQUIP.regExpDate = SASDGetValue(gSaSc, rcode, "REG_EXP_DATE")
   EQUIP.regReasonCode = SASDGetValue(gSaSc, rcode, "REG_REASON_CODE")
   EQUIP.regReasonName = SASDGetValue(gSaSc, rcode, "REG_REASON_NAME")
   EQUIP.insurLawNo = SASDGetValue(gSaSc, rcode, "INSUR_LAW_NO")
   EQUIP.insurLawEffDate = SASDGetValue(gSaSc, rcode, "INSUR_LAW_EFF_DATE")
   EQUIP.insurLawExpDate = SASDGetValue(gSaSc, rcode, "INSUR_LAW_EXP_DATE")
   EQUIP.insurLawPriceCode = SASDGetValue(gSaSc, rcode, "INSUR_LAW_PRICE_CODE")
   EQUIP.insurLawPriceName = SASDGetValue(gSaSc, rcode, "INSUR_LAW_PRICE_NAME")
   
   tmpGroup = SASDGetValue(gSaSc, rcode, "INSUR_LAW_GRP_NAME")
   If EQUIP.insurLawPriceName <> "" And tmpGroup <> "" Then
      EQUIP.insurLawPriceName = EQUIP.insurLawPriceName & " (" & tmpGroup & ")"
   End If
   
   EQUIP.insurLawPrice = SASDGetValue(gSaSc, rcode, "INSUR_LAW_PRICE")
   EQUIP.insurLawCopCode = SASDGetValue(gSaSc, rcode, "INSUR_LAW_COP_CODE")
   EQUIP.insurLawCopName = SASDGetValue(gSaSc, rcode, "INSUR_LAW_COP_NAME")
   EQUIP.insurLawFileId = SASDGetValue(gSaSc, rcode, "INSUR_LAW_FILE_ID")
   '   mOldInsurLawFileId = EQUIP.insurLawFileId
   If EQUIP.insurLawFileId <> "" Then
      lblInsurLawFileStatus.Caption = "มีไฟล์กรมธรรม์"
      cmdInsurLaw.Caption = "รายละเอียดไฟล์กรมธรรม์"
   Else
      lblInsurLawFileStatus.Caption = "ไม่มีไฟล์กรมธรรม์"
      cmdInsurLaw.Caption = "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
   End If
   
   EQUIP.insurClsType = SASDGetValue(gSaSc, rcode, "INSUR_CLS_TYPE")
   EQUIP.insurClsNo = SASDGetValue(gSaSc, rcode, "INSUR_CLS_NO")
   EQUIP.insurClsEffDate = SASDGetValue(gSaSc, rcode, "INSUR_CLS_EFF_DATE")
   EQUIP.insurClsExpDate = SASDGetValue(gSaSc, rcode, "INSUR_CLS_EXP_DATE")
   EQUIP.insurClsPriceCode = SASDGetValue(gSaSc, rcode, "INSUR_CLS_PRICE_CODE")
   EQUIP.insurClsPriceName = SASDGetValue(gSaSc, rcode, "INSUR_CLS_PRICE_NAME")
   
   tmpGroup = SASDGetValue(gSaSc, rcode, "INSUR_CLS_GRP_NAME")
   If EQUIP.insurClsPriceName <> "" And tmpGroup <> "" Then
      EQUIP.insurClsPriceName = EQUIP.insurClsPriceName & " (" & tmpGroup & ")"
   End If
   
   EQUIP.insurClsPrice = SASDGetValue(gSaSc, rcode, "INSUR_CLS_PRICE")
   EQUIP.insurClsCopCode = SASDGetValue(gSaSc, rcode, "INSUR_CLS_COP_CODE")
   EQUIP.insurClsCopName = SASDGetValue(gSaSc, rcode, "INSUR_CLS_COP_NAME")
   
   EQUIP.insurClsFileId = SASDGetValue(gSaSc, rcode, "INSUR_CLS_FILE_ID")
   '  mOldInsurClsFileId = EQUIP.insurClsFileId
   If EQUIP.insurClsFileId <> "" Then
      lblInsurClsFileStatus.Caption = "มีไฟล์กรมธรรม์"
      cmdInsurCls.Caption = "รายละเอียดไฟล์กรมธรรม์"
   Else
      lblInsurClsFileStatus.Caption = "ไม่มีไฟล์กรมธรรม์"
      cmdInsurCls.Caption = "เพิ่ม/แก้ไข ไฟล์กรมธรรม์"
   End If
   
   EQUIP.eqConNo = SASDGetValue(gSaSc, rcode, "EQ_CON_NO")
   txtCon_no.tag = EQUIP.eqConNo

   EQUIP.RentGroupCode = SASDGetValue(gSaSc, rcode, "RENT_GROUP_CODE")
   mRENT_GROUP_CODE = EQUIP.RentGroupCode
   EQUIP.RentGroupName = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   mRENT_GROUP_NAME = EQUIP.RentGroupName

   EQUIP.rentCondCode = SASDGetValue(gSaSc, rcode, "RENT_COND_CODE")
   mRENT_COND_CODE = SASDGetValue(gSaSc, rcode, "RENT_COND_CODE")
   EQUIP.rentCondName = SASDGetValue(gSaSc, rcode, "RENT_COND_CODE")
   mRENT_COND_NAME = SASDGetValue(gSaSc, rcode, "RENT_COND_NAME")
   
   EQUIP.rentCondName = SASDGetValue(gSaSc, rcode, "RENT_COND_NAME")
   EQUIP.ownerOrgId = SASDGetValue(gSaSc, rcode, "OWNER_ORG_ID")
   mORG_ID = SASDGetValue(gSaSc, rcode, "OWNER_ORG_ID")
   
   EQUIP.ownerOrgCode = Format_Org(SASDGetValue(gSaSc, rcode, "OWNER_ORG_CODE") & SASDGetValue(gSaSc, rcode, "OWNER_ORG_SUBCODE"))
   EQUIP.ownerOrgName = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME") ' ชื่อหน่วยงานต้นสังกัด
   EQUIP.rentOrgCode = Format_Org(SASDGetValue(gSaSc, rcode, "RENT_ORG_CODE"))
   EQUIP.rentOrgName = SASDGetValue(gSaSc, rcode, "RENT_ORG_NAME") ' ชื่อหน่วยงานผู้ควบคุม
   EQUIP.eqStatus = CheckStatusCode(SASDGetValue(gSaSc, rcode, "EQ_STATUS"), SASDGetValue(gSaSc, rcode, "CON_END_DATE")) ' สถานะเครื่องจักร
   EQUIP.eqStatusName = CheckStatusName(SASDGetValue(gSaSc, rcode, "EQ_STATUS"), , SASDGetValue(gSaSc, rcode, "CON_END_DATE")) ' สถานะเครื่องจักร
   EQUIP.flagTransEquip = CheckFlagForTrans(SASDGetValue(gSaSc, rcode, "FLAG_TRANS_EQUIP")) ' การโอนเปลี่ยนประเภทเงินทุนฯ
   EQUIP.eqIndId = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
   EQUIP.eqIndAbbr = SASDGetValue(gSaSc, rcode, "EQ_IND_ABBR") ' ชื่อสภาพโดยย่อ

   EQUIP.regTypeId = SASDGetValue(gSaSc, rcode, "REG_TYPE_ID") ' รหัสอ้างอิงรหัสทะเบียน cbo
   'mREG_TYPE_NAME = SASDGetValue(gSASc, rcode, "REG_TYPE_NAME") ' รหัสอ้างอิงรหัสทะเบียน cbo
   mREG_TYPE_NAME = SASDGetValue(gSaSc, rcode, "REG_TYPE_CODE") & " " & SASDGetValue(gSaSc, rcode, "REG_TYPE_NAME")
   EQUIP.regTypeName = mREG_TYPE_NAME

   EQUIP.ChassisNum = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM") ' หมายเลขตัวรถ
   EQUIP.chassisPos = SASDGetValue(gSaSc, rcode, "CHASSIS_POS") ' ตำแหน่งหมายเลขตัวรถ
   mENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
   '01/03/2548
   EQUIP.EngineNum = mENGINE_NUM
   '01/03/2548
   EQUIP.engineCurNum = SASDGetValue(gSaSc, rcode, "ENGINE_CUR_NUM") ' หมายเลขเครื่องยนต์ที่จดทะเบียน
   EQUIP.enginePos = SASDGetValue(gSaSc, rcode, "ENGINE_POS") ' ตำแหน่งหมายเลขเครื่องยนต์
   EQUIP.LicenseNum = SASDGetValue(gSaSc, rcode, "LICENSE_NUM") ' หมายเลขทะเบียนเครื่องจักร
   EQUIP.licenseProvinceId = SASDGetValue(gSaSc, rcode, "LICENSE_PRV_ID") 'จังหวัดในหมายเลขทะเบียน
   mLICENSE_PRV_ID = EQUIP.licenseProvinceId
   EQUIP.registerFileId = SASDGetValue(gSaSc, rcode, "REGISTER_FILE_ID")
   EQUIP.GpsFileID = SASDGetValue(gSaSc, rcode, "GPS_FILE_ID")
   If EQUIP.registerFileId <> "" Then
      lblRegisterFileStatus.Caption = "มีไฟล์ใบคู่มือจดทะเบียนรถ"
      cmdFileRegister.Caption = "รายละเอียดไฟล์ใบคู่มือจดทะเบียนรถ"
   Else
      lblRegisterFileStatus.Caption = "ไม่มีไฟล์ใบคู่มือจดทะเบียนรถ"
      cmdFileRegister.Caption = "เพิ่ม/แก้ไข ไฟล์ใบคู่มือจดทะเบียนรถ"
   End If
   If EQUIP.GpsFileID <> "" Then
      lblGpsFileStatus.Caption = "มีไฟล์หนังสือรับรองการติดตั้ง GPS"
      cmdFileGps.Caption = "รายละเอียดไฟล์หนังสือรับรองการติดตั้ง GPS"
   Else
      lblGpsFileStatus.Caption = "ไม่มีไฟล์หนังสือรับรองการติดตั้ง GPS"
      cmdFileGps.Caption = "เพิ่ม/แก้ไข ไฟล์หนังสือรับรองการติดตั้ง GPS"
   End If
   EQUIP.PrvName = Trim$(SASDGetValue(gSaSc, rcode, "PRV_NAME"))
   EQUIP.replDohId = SASDGetValue(gSaSc, rcode, "REPL_DOH_ID")
   EQUIP.DohIdFrom = SASDGetValue(gSaSc, rcode, "ENGINE_CUR_DOH_ID")
   EQUIP.DohNoFrom = SASDGetValue(gSaSc, rcode, "ENGINE_CUR_DOH_NO")
   EQUIP.capacity = SASDGetValue(gSaSc, rcode, "CAPACITY")
   
   mPRV_NAME = Trim$(SASDGetValue(gSaSc, rcode, "PRV_NAME"))

   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER") ' ผู้สร้าง
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")) ' วันที่สร้าง
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER") ' ผู้ปรับปรุง
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")) ' วันที่ปรับปรุง

   mEQ_CON_ID = SASDGetValue(gSaSc, rcode, "EQ_CON_ID") ' รหัสสัญญา / หนังสืออนุมัติ
   EQUIP.eqMoneyTypeName = (SASDGetValue(gSaSc, rcode, "EQ_MONEY_TYPE_NAME")) 'ชื่อประเภทเงิน
   EQUIP.eqMoneyTypeCode = (SASDGetValue(gSaSc, rcode, "EQ_MONEY_TYPE_CODE")) 'ชื่อประเภทเงิน
   EQUIP.recQTY = gSaSc.SASDGetValue(rcode, "REC_QTY")             ' จำนวนเครื่องจักรที่บันทึกไปแล้ว
   EQUIP.Quantity = SASDGetValue(gSaSc, rcode, "QUANTITY")    ' จำนวนเครื่องจักร
   EQUIP.EQTypeCode = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")    ' รหัสเครื่องจักร
   EQUIP.eqTypeName = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")  ' ชื่อเครื่องจักร

   EQUIP.eqMakeCode = SASDGetValue(gSaSc, rcode, "EQ_MAKE_CODE")      ' รหัสยี่ห้อเครื่องจักร
   EQUIP.eqMakeName = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME")    ' ชื่อยี่ห้อเครื่องจักร

   EQUIP.eqCapCode = SASDGetValue(gSaSc, rcode, "EQ_CAP_CODE")       ' รหัสสมรรถนะ
   EQUIP.eqCapName = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")     ' ชื่อสมรรถนะเครื่องจักร
   EQUIP.enTypeCode = SASDGetValue(gSaSc, rcode, "EN_TYPE_CODE")     ' รหัสต้นกำลัง
   EQUIP.enTypeName = SASDGetValue(gSaSc, rcode, "EN_TYPE_NAME")   ' ชื่อเครื่องยนต์ต้นกำลัง
   EQUIP.eqModelCode = SASDGetValue(gSaSc, rcode, "EQ_MODEL_CODE")     ' รหัสรุ่นเครื่องจักร
   EQUIP.eqModelName = SASDGetValue(gSaSc, rcode, "EQ_MODEL_NAME")   ' ชื่อรุ่นเครื่องจักร

   sMonth = SASDGetValue(gSaSc, rcode, "TAX_MONTH")

   If IsNumeric(sMonth) And val(sMonth) > 0 And val(sMonth) < 13 Then
      EQUIP.taxmonth = LongMonthTH(sMonth)    ' งวดภาษี
   Else
      EQUIP.taxmonth = ""
   End If

   EQUIP.partRequestNo = SASDGetValue(gSaSc, rcode, "PART_REQUEST_NO") ' เลขที่ใบเบิก

   'txtDate(0).Text = ThaiDate(SASDGetValue(gSASc, rcode, "LICENSE_DATE"))   ' วันที่จดทะเบียน
   If (SASDGetValue(gSaSc, rcode, "LICENSE_DATE")) <> "" Then
      EQUIP.licenseDate = SASDGetValue(gSaSc, rcode, "LICENSE_DATE")   ' วันที่จดทะเบียน
   Else
      EQUIP.licenseDate = ""
   End If
   
   '23/06/2555
   If (SASDGetValue(gSaSc, rcode, "DISPOSAL_DATE")) <> "" Then
      EQUIP.disposalDate = SASDGetValue(gSaSc, rcode, "DISPOSAL_DATE") 'วันที่จำหน่าย
   Else
      EQUIP.disposalDate = ""
   End If
   
   If (SASDGetValue(gSaSc, rcode, "STOP_USE_DATE")) <> "" Then
      EQUIP.stopUseDate = SASDGetValue(gSaSc, rcode, "STOP_USE_DATE")   ' หยุดใช้เมื่อวันที่
   Else
      EQUIP.stopUseDate = ""
   End If
   '======================================================================================
   
   EQUIP.receiptDate = ThaiDate(SASDGetValue(gSaSc, rcode, "RECEIPT_DATE")) 'วันตรวจรับ
   EQUIP.warrantyEffDate = SASDGetValue(gSaSc, rcode, "WARRANTY_EFF_DATE")   ' วันที่เริ่มการรับประกัน
   EQUIP.warrantyExpDate = SASDGetValue(gSaSc, rcode, "WARRANTY_EXP_DATE")   ' วันที่สิ้นสุดการรับประกัน
   EQUIP.refTypeName = SASDGetValue(gSaSc, rcode, "REF_TYPE_NAME") ' ชื่ออ้างอิงของประเภทเงิน
   EQUIP.refTypeCode = SASDGetValue(gSaSc, rcode, "REF_TYPE_CODE")
   
   EQUIP.accessory = SASDGetValue(gSaSc, rcode, "ACCESSORY")  ' อุปกรณ์ประจำเครื่องจักร
   EQUIP.supDonName = SASDGetValue(gSaSc, rcode, "SUP_DON_NAME")  ' ชื่อผู้ขาย / บริจาค
   EQUIP.supDonAddr = SASDGetValue(gSaSc, rcode, "SUP_DON_ADDR")  ' ที่อยู่ผู้ขาย / บริจาค
   EQUIP.dealerName = SASDGetValue(gSaSc, rcode, "DEALER_NAME")  ' ชื่อตัวแทนจำหน่าย
   EQUIP.dealerAddr = SASDGetValue(gSaSc, rcode, "DEALER_ADDR")   ' ที่อยู่ตัวแทนจำหน่าย

   EQUIP.enMakeName = SASDGetValue(gSaSc, rcode, "EN_MAKE_NAME")  ' ชื่อยี่ห้อเครื่องยนต์
   EQUIP.enModel = SASDGetValue(gSaSc, rcode, "EN_MODEL")  ' รุ่นเครื่องยนต์

   EQUIP.dimWidth = SASDGetValue(gSaSc, rcode, "DIM_WIDTH")   '   ขนาดตัวเครื่องจักร กว้าง
   EQUIP.dimLength = SASDGetValue(gSaSc, rcode, "DIM_LENGTH") '  ขนาดตัวเครื่องจักร ยาว
   EQUIP.dimHeight = SASDGetValue(gSaSc, rcode, "DIM_HEIGHT") '  ขนาดตัวเครื่องจักร สูง
   EQUIP.weight = SASDGetValue(gSaSc, rcode, "WEIGHT") '   น้ำหนักเครื่องจักร (กก.)
   EQUIP.playLoad = SASDGetValue(gSaSc, rcode, "PLAY_LOAD")      '   น้ำหนักบรรทุก (กก.)
   EQUIP.grossWT = SASDGetValue(gSaSc, rcode, "GROSS_WT") ' น้ำหนักรวม (กก.)
   EQUIP.taskCode = SASDGetValue(gSaSc, rcode, "EQ_TASK_CODE")
   EQUIP.taskName = SASDGetValue(gSaSc, rcode, "EQ_TASK_NAME")

   mIMAGE_ID = ""
   mIMAGE_ID_OLD = ""
   mIMAGE_TYPE = ""
   
   EQUIP.imageId = gSaSc.SASDGetValue(rcode, "IMAGE_ID")
   EQUIP.imageType = gSaSc.SASDGetValue(rcode, "IMAGE_TYPE")
   mIMAGE_ID = gSaSc.SASDGetValue(rcode, "IMAGE_ID")
   mIMAGE_ID_OLD = mIMAGE_ID
   mIMAGE_TYPE = gSaSc.SASDGetValue(rcode, "IMAGE_TYPE")

   EQUIP.MFGYear = SASDGetValue(gSaSc, rcode, "MFG_YEAR") ' ปีค.ศ.ที่ผลิต
   EQUIP.pcCountry = SASDGetValue(gSaSc, rcode, "PC_COUNTRY")   ' ประเทศที่ผลิต
   EQUIP.Remark = SASDGetValue(gSaSc, rcode, "REMARK")   ' หมายเหตุ
   EQUIP.licenseType = SASDGetValue(gSaSc, rcode, "LICENSE_TYPE")
   
   EQUIP.ecoLifeDoh = SASDGetValue(gSaSc, rcode, "ECO_LIFE_DOH")
   EQUIP.ecoLifeMof = SASDGetValue(gSaSc, rcode, "ECO_LIFE_MOF")
   EQUIP.ecoLifeIn = SASDGetValue(gSaSc, rcode, "ECO_LIFE_IN")

   EQUIP.renterId = SASDGetValue(gSaSc, rcode, "RENTER_ID")
   EQUIP.renterCode = SASDGetValue(gSaSc, rcode, "RENTER_CODE")
   EQUIP.renterName = SASDGetValue(gSaSc, rcode, "RENTER_NAME")
   
   If Not FillData Then GoTo BEFORE_EXIT
      
   LoadDataMskDoh_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMskDoh_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataOverhaul() As Boolean
   On Error GoTo ErrHandle

   Dim i As Long
   Dim pData() As String
   
   If UBound(Overhaul) < 0 Then GoTo BEFORE_EXIT
      
   mArray3.Clear
   
   ReDim pData(0 To CONST_OVERHAUL_COL_COUNT - 1) As String
   
   For i = 0 To UBound(Overhaul) - 1
      pData(CONST_OVERHAUL_SEQ_NO) = i + 1
      pData(CONST_OVERHAUL_USEABLE_DATE) = ThaiDate(Overhaul(i).usableDate)
      pData(CONST_OVERHAUL_COST) = Format_Money(Overhaul(i).overhaulCost)
      pData(CONST_OVERHAUL_INCRESS_AGE) = Overhaul(i).increaseAge
      mArray3.Add pData
   Next i
   
   mGridEX3.Rebind

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOverhaul")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOverhaul", gErrhandler.LastErrMsg
End Function

Private Function LoadDataIntoGrid() As Boolean
   On Error GoTo ErrHandle

   Dim pData() As String

   LoadDataIntoGrid = False

   LoadDataIntoGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataIntoGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadDataIntoGrid", gErrhandler.LastErrMsg
End Function


Private Function ValidateRent_id() As Boolean
   On Error GoTo ErrHandle

   ValidateRent_id = False
   
   If Trim$(txtRent_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label72.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRent_id.enabled Then txtRent_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtRent_id.Text) Or Len(Trim$(txtRent_id.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label72.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRent_id.enabled Then txtRent_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtRent_id.Text) <> Trim$(mRENT_GROUP_CODE) Then
      If Not LoadDataRent_id Then
         mLock.UnlockUI
         If txtRent_id.enabled Then txtRent_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      txtRent_name.Text = mRENT_GROUP_NAME
   End If
   ValidateRent_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateMake_id() As Boolean
   On Error GoTo ErrHandle

   ValidateMake_id = False
   
   If Not IsNumeric(txtMake_id.Text) Or Len(Trim$(txtMake_id.Text)) < 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ยี่ห้อเครื่องยนต์", , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMake_id.enabled Then txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtMake_id.Text) <> Trim$(mMAKE_CODE) Then
      If Not LoadDataRent_id Then
         mLock.UnlockUI
         If txtRent_id.enabled Then txtRent_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      txtRent_name.Text = mRENT_GROUP_NAME
   End If
   ValidateMake_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function

Private Function LoadData_Make_Id() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sChek As String
   Dim sBrandId As String

   LoadData_Make_Id = False
   
   sBrandId = Trim$(txtMake_id.Text)
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label41.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   txtMake_name.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   mMAKE_CODE = Trim$(txtMake_id.Text)
 
   LoadData_Make_Id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle

   Dim sProvince As String
   Dim i As Long

   ValidateData = False

   If opt1.value = True Then
      If Not Validate_MskDoh_id(mskDoh_id, True, Label2.Caption) Then
         mLock.UnlockUI
         If mskDoh_id.enabled Then mskDoh_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
      
   If Trim$(txtCon_no.Text) = "" Then 'สัญญา/หนังสืออนุมัติ
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCon_no.enabled Then txtCon_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtCon_no.tag <> txtCon_no.Text Then
      If Not LoadDataCon_no Then Call ClearFieldNonCleartxtCon_no: GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_DOC_DATE).Text, True, , Label38.Caption, , False) Then
      'Call GetResMsg(0, GetMsg(Missing_Data, Label38.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(CD_DOC_DATE).enabled Then mskDate(CD_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(MskOrg_id, , Label9.Caption) Then mLock.UnlockUI: If MskOrg_id.enabled Then MskOrg_id.SetFocus: GoTo BEFORE_EXIT
   If Not LoadDataOrg Then mLock.UnlockUI: If MskOrg_id.enabled Then MskOrg_id.SetFocus: GoTo BEFORE_EXIT
   
   If Not ValidateRent_id Then GoTo BEFORE_EXIT
   
   If Trim$(cboRent.listindex) = -1 And Trim$(cboRent.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label73.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboRent.enabled Then cboRent.SetFocus
      GoTo BEFORE_EXIT
   End If
  
   If cboRent.ListCount <> 0 Then
      For i = 0 To UBound(mCboRent)
         If mCboRent(i, 1) = cboRent.Text Then
            cboRent.Text = mCboRent(i, 1)
            cboRent.listindex = i
            Exit For
         End If
      Next i
   End If
   
   If Trim$(cboRent.Text) <> Trim$(mRENT_COND_NAME) Then
      If Trim$(cboRent.listindex) = -1 And Trim$(cboRent.Text) <> "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label22.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboRent.enabled Then
            Call stbDetail.Click_Tab(0)
            cboRent.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
      
   If Trim$(txtEnMake_name.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ยี่ห้อเครื่องยนต์", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEnMake_id.enabled Then txtEnMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtModel_Motor.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รุ่นเครื่องยนต์", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtModel_Motor.enabled Then txtModel_Motor.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboObtainEquip.Text = CBO_OBTAIN_U Then
      If mskDohNo.Text = ClearMskEd(mskDohNo) Then
         Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขถูกทดแทน", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDohNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      If mReplDohId = "" Then
         If Not GetDOH(mskDohNo.Text, BUDGET_EQUIP_TYPE, mReplDohId) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขถูกทดแทน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            Call stbDetail.Click_Tab(0)
            If mskDohNo.enabled Then mskDohNo.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
'      If mFromDohId = mReplDohId Then
'         Call MsgBox("หมายเลขถูกทดแทนซ้ำกับหมายเลขเครื่องจักรกลปัจจุบัน โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         Call stbDetail.Click_Tab(0)
'         If mskDohNo.enabled Then
'            mskDohNo.SetFocus
'         ElseIf mskDohNoFrom.enabled Then
'            mskDohNoFrom.SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      End If
      If mDoh_ID = mReplDohId Then
         Call MsgBox("หมายเลขถูกทดแทนซ้ำกับหมายเลขเครื่องจักรกล โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDohNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If txtReplDohYear.Text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblReplDohYear.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(0)
         If txtReplDohYear.enabled Then txtReplDohYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not IsNumeric(txtReplDohYear.Text) Or Len(txtReplDohYear.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblReplDohYear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(0)
         If txtReplDohYear.enabled Then txtReplDohYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If val(txtReplDohYear.Text) < 2533 Or val(txtReplDohYear.Text) > CInt(gUser.Default_Budget_Year) + 1 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณที่ทดแทน", " ต้องอยู่ระหว่างปี 2533 - " & CInt(gUser.Default_Budget_Year) + 1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         Call stbDetail.Click_Tab(0)
         If txtReplDohYear.enabled Then txtReplDohYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      
'      Dim curBudgetYear As String
'      curBudgetYear = GetBudgetYear(ThaiDate((left$(gCurrentDateTime, 10))))
'      If val(curBudgetYear) < val(txtReplDohYear.Text) Then
'         Call GetResMsg(0, GetMsg(Invalid_Data, lblReplDohYear.Caption, " [ต้องไม่เกินปีปัจจุบัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         Call stbDetail.Click_Tab(0)
'         If txtReplDohYear.enabled Then txtReplDohYear.SetFocus
'         GoTo BEFORE_EXIT
'      End If

   End If
  
   If GetListIndexByText(cboTask) < 0 And cboTask.Text <> "" And cboTask.Text <> EQUIP.taskName Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ลักษณะงาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboTask.enabled Then
         Call stbDetail.Click_Tab(0)
         cboTask.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboSetType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชุดเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      cboSetType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboObtainEquip.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภท", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      cboObtainEquip.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtCar_Colour.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "สีเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCar_Colour.enabled Then
         Call stbDetail.Click_Tab(0)
         txtCar_Colour.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboLicenseType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รูปแบบเลขทะเบียน", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      cboLicenseType.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtCar_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label3.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCar_id.enabled Then
         Call stbDetail.Click_Tab(0)
         txtCar_id.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not ValidateLicenseType Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบหมายเลขทะเบียน ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbDetail.Click_Tab(0)
      txtCar_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboProvince.Text <> "" Then
      For i = 0 To cboProvince.ListCount - 1
         If cboProvince.Text = mProvince(i, 3) Then
            sProvince = mProvince(i, 0)
            Exit For
         Else
            sProvince = ""
         End If
      Next i
   ElseIf cboLicenseType.Text <> "-" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label48.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboProvince.enabled Then
         Call stbDetail.Click_Tab(0)
         cboProvince.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If sProvince = "" And cboLicenseType.Text <> "-" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label48.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboProvince.enabled Then
         Call stbDetail.Click_Tab(0)
         cboProvince.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
  
   If Trim$(txtNum_car.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label10.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Click_Tab (0)
      If txtNum_car.enabled Then
         txtNum_car.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPosition_car.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label14.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Click_Tab (0)
      If txtPosition_car.enabled Then txtPosition_car.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtNum_motor.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label13.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Click_Tab (0)
      If txtNum_motor.enabled Then txtNum_motor.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtNum_motor_first.enabled = True And Trim$(txtNum_motor_first.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label13.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Click_Tab (0)
      If txtNum_motor.enabled Then txtNum_motor.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(chkOldDoh.value) <> 0 Then
      If mskDohNoFrom.Text = ClearMskEd(mskDohNoFrom) Then
         Call GetResMsg(0, GetMsg(Missing_Data, "จากหมายเลขเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Click_Tab (0)
         mskDohNoFrom.enabled = True
         cmdDohNoFrom.enabled = True
         mskDohNoFrom.SetFocus
         GoTo BEFORE_EXIT
      End If
      If mFromDohId = "" Then
         If Not GetDOH(mskDohNoFrom.Text, BUDGET_EQUIP_TYPE, mFromDohId) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "จากหมายเลขเครื่องจักรกล", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Click_Tab (0)
            mskDohNoFrom.enabled = True
            mskDohNoFrom.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Trim$(txtPosition_motor.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label15.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Click_Tab (0)
      If txtPosition_motor.enabled Then txtPosition_motor.SetFocus
      GoTo BEFORE_EXIT
   End If
    
   If Trim$(cboTax_Date.Text) <> "" Then
      For i = 0 To cboTax_Date.ListCount
         If cboTax_Date.List(i) = cboTax_Date.Text Then
            cboTax_Date.listindex = i
            Exit For
         End If
      Next i

      If cboTax_Date.listindex = -1 And Trim$(cboTax_Date.Text) <> "" Then                'งวดภาษี
         Call GetResMsg(0, GetMsg(Invalid_Data, Label30.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboTax_Date.enabled Then
            stbDetail.Click_Tab (4 - AdjTabIndex)
            cboTax_Date.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'วันจดทะเบียน
   If mskDate(mCONST_LICENSE_DATE).Text <> gConstMskDate Then
      If Not Validate_Date(mskDate(mCONST_LICENSE_DATE).Text, , , Label6.Caption, True, False) Then
         mLock.UnlockUI
         If mskDate(mCONST_LICENSE_DATE).enabled Then
            Call stbDetail.Click_Tab(4 - AdjTabIndex)
            mskDate(mCONST_LICENSE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(cboCar_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทการจดทะเบียน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCar_id.enabled Then
         stbDetail.Click_Tab (4 - AdjTabIndex)
         cboCar_id.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If GetListIndexByText(cboCar_id) < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประเภทการจดทะเบียน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboCar_id.enabled Then
         stbDetail.Click_Tab (4 - AdjTabIndex)
         cboCar_id.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_REG_EXP_DATE).Text, , , "วันสิ้นอายุภาษีล่าสุด", , False) Then
      mLock.UnlockUI
      If mskDate(CD_REG_EXP_DATE).enabled Then
         stbDetail.Click_Tab (4 - AdjTabIndex)
         mskDate(CD_REG_EXP_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CD_REG_EXP_DATE).Text <> gConstMskDate Then
      If ValidateDateFromTo(mskDate(CD_REG_EXP_DATE).Text, currDate, "", "", False, False) Then
         
         If GetListIndexByText(cboReason) < 0 And cboReason.Text <> "" Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "สาเหตุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboReason.enabled Then
               stbDetail.Click_Tab (4 - AdjTabIndex)
               cboReason.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If cboCar_id.ListCount <> 0 Then
      For i = 0 To UBound(mCar_id)
         If mCar_id(i, 1) & " " & mCar_id(i, 2) = cboCar_id.Text Then
            cboCar_id.Text = mCar_id(i, 1) & " " & mCar_id(i, 2)
            cboCar_id.listindex = i
            Exit For
         End If
      Next i
   End If
   
   If Trim$(cboCar_id.Text) <> Trim$(mREG_TYPE_NAME) Then
      If Trim$(cboCar_id.listindex) = -1 And Trim$(cboCar_id.Text) <> "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label26.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboCar_id.enabled Then
            stbDetail.Click_Tab (4 - AdjTabIndex)
            cboCar_id.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateInsureLaw Then GoTo BEFORE_EXIT
   
   If Not ValidateDateFormat(mskDate(CD_INSUR_LAW_EFF_DATE).Text, False) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ระยะเวลาคุ้มครอง วันที่", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(CD_INSUR_LAW_EFF_DATE).enabled Then
         Call stbDetail.Click_Tab(5 - AdjTabIndex)
         mskDate(CD_INSUR_LAW_EFF_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not ValidateDateFormat(mskDate(CD_INSUR_LAW_EXP_DATE).Text, False) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ระยะเวลาคุ้มครอง วันที่ (ถึง)", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(CD_INSUR_LAW_EXP_DATE).enabled Then
         Call stbDetail.Click_Tab(5 - AdjTabIndex)
         mskDate(CD_INSUR_LAW_EXP_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateInsureCls Then GoTo BEFORE_EXIT
   
   If Not ValidateDateFormat(mskDate(CD_INSUR_CLS_EFF_DATE).Text, False) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ระยะเวลาคุ้มครอง วันที่ ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      If mskDate(CD_INSUR_CLS_EFF_DATE).enabled Then
         Call stbDetail.Click_Tab(5 - AdjTabIndex)
         mskDate(CD_INSUR_CLS_EFF_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not ValidateDateFormat(mskDate(CD_INSUR_CLS_EXP_DATE).Text, False) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ระยะเวลาคุ้มครอง วันที่(ถึง) ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      If mskDate(CD_INSUR_CLS_EXP_DATE).enabled Then
         Call stbDetail.Click_Tab(5 - AdjTabIndex)
         mskDate(CD_INSUR_CLS_EXP_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If mInsurLawFileId <> "" Then
      If Not ValidateInsureLaw Then GoTo BEFORE_EXIT
   End If
   
   If mInsurClsFileId <> "" Then
      If Not ValidateInsureCls Then GoTo BEFORE_EXIT
   End If
   
   If chkStop.value = checked And mskStopDate.Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "งันที่หยุดใช้งาน", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Click_Tab (4)
      If mskStopDate.enabled Then mskStopDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDateFormat(data As String, require As Boolean) As Boolean
   On Error GoTo ErrHandle

   ValidateDateFormat = False
   
   If data = gConstMskDate And Not (require) Then ValidateDateFormat = True: GoTo BEFORE_EXIT
   
   If data = gConstMskDate And require Then GoTo BEFORE_EXIT
   
   If Not Validate_Date(data, require, , , False, False) Then GoTo BEFORE_EXIT
   
   ValidateDateFormat = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDateFormat")
   Err.Raise gErrhandler.LastErrNo, "ValidateDateFormat", gErrhandler.LastErrMsg
End Function

Private Function ValidateInsureLaw() As Boolean
   On Error GoTo ErrHandle

   ValidateInsureLaw = False
   Dim i As Long

   If mskDate(CD_INSUR_LAW_EFF_DATE).Text <> gConstMskDate Or mskDate(CD_INSUR_LAW_EXP_DATE).Text <> gConstMskDate Or _
      Trim$(txtInsurLawNo.Text) <> "" Or cboInsurLawType.Text <> "" Or mInsurLawFileId <> "" Then
                         
      If Trim$(txtInsurLawNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "กรมธรรม์ (ภาคบังคับ) เลขที่ ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtInsurLawNo.enabled Then
            Call stbDetail.Click_Tab(5 - AdjTabIndex)
            txtInsurLawNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If mskDate(CD_INSUR_LAW_EFF_DATE).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ระยะเวลาคุ้มครอง วันที่", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskDate(CD_INSUR_LAW_EFF_DATE).enabled Then
            Call stbDetail.Click_Tab(5 - AdjTabIndex)
            mskDate(CD_INSUR_LAW_EFF_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
         
      If mskDate(CD_INSUR_LAW_EXP_DATE).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ระยะเวลาคุ้มครอง วันที่ (ถึง)", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskDate(CD_INSUR_LAW_EXP_DATE).enabled Then
            Call stbDetail.Click_Tab(5 - AdjTabIndex)
            mskDate(CD_INSUR_LAW_EXP_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
                  
      '      If cboInsurClsType.ListCount <> 0 Then
      '         For i = 0 To UBound(mCboInsurClsType)
      '            If mCboInsurClsType(i, 0) = cboInsurClsType.Text Then
      '               cboInsurClsType.Text = mCboInsurClsType(i, 1)
      '               cboInsurClsType.listindex = i
      '               Exit For
      '            End If
      '         Next i
      '      End If
     
   End If
   ValidateInsureLaw = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateInsureLaw")
   Err.Raise gErrhandler.LastErrNo, "ValidateInsureLaw", gErrhandler.LastErrMsg
End Function

Private Function ValidateInsureCls() As Boolean
   On Error GoTo ErrHandle

   Dim i As Long

   ValidateInsureCls = False

   If mskDate(CD_INSUR_CLS_EFF_DATE).Text <> gConstMskDate Or mskDate(CD_INSUR_CLS_EXP_DATE).Text <> gConstMskDate Or _
      Trim$(txtInsurClsNo.Text) <> "" Or cboInsurClsType.Text <> "" Or mInsurClsFileId <> "" Then
                           
      If Trim$(txtInsurClsNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "กรมธรรม์ (ภาคสมัครใจ) เลขที่ ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtInsurClsNo.enabled Then
            Call stbDetail.Click_Tab(5 - AdjTabIndex)
            txtInsurClsNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If mskDate(CD_INSUR_CLS_EFF_DATE).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ระยะเวลาคุ้มครอง วันที่", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskDate(CD_INSUR_CLS_EFF_DATE).enabled Then
            Call stbDetail.Click_Tab(5 - AdjTabIndex)
            mskDate(CD_INSUR_CLS_EFF_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
         
      If mskDate(CD_INSUR_CLS_EXP_DATE).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ระยะเวลาคุ้มครอง วันที่ (ถึง)", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskDate(CD_INSUR_CLS_EXP_DATE).enabled Then
            Call stbDetail.Click_Tab(5 - AdjTabIndex)
            mskDate(CD_INSUR_CLS_EXP_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
     
   End If
   
   ValidateInsureCls = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateInsureCls")
   Err.Raise gErrhandler.LastErrNo, "ValidateInsureCls", gErrhandler.LastErrMsg
End Function

Private Function MycmdSaveClick() As Boolean
   On Error GoTo ErrHandle

   MycmdSaveClick = False
   
   If Not ValidateData Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not InsertData Then
         mLock.UnlockUI: If cmdSave.enabled Then cmdSave.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If opt1.value = True Then mLock.UnlockUI: If mskDoh_id.enabled Then mskDoh_id.SetFocus
      If opt2.value = True Then mLock.UnlockUI: If txtCon_no.enabled Then txtCon_no.SetFocus
      
   ElseIf iMode = edit Then
      If Not UpdateData Then
         mLock.UnlockUI: If cmdSave.enabled Then cmdSave.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      mCheckMskDoh = ""
      Call ClearField_Except_MskDoh
   End If
   
   If Trim$(mIMAGE_ID) <> "" And Trim$(mIMAGE_TYPE) <> "" Then
      If Trim$(mIMAGE_POSITION) <> "" Then
         Call AddImage_ToSever(mIMAGE_POSITION, mIMAGE_ID, gSmtisConnectType.Insure)
      End If
   Else
      If Trim$(mIMAGE_ID_OLD) <> "" Then
         Call DeleteFile(CLng(mIMAGE_ID_OLD), gSmtisConnectType.Insure)
      End If
   End If
   
   iMode = Ready
   'opt1.value = True
   
   If Not LoadDataMskDoh_id Then Call ClearField_Except_MskDoh: GoTo BEFORE_EXIT
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   cmdDoh_id.enabled = cBoolTag(cmdDoh_id.tag)
   cmdSearch.enabled = cBoolTag(cmdSearch.tag)
   mskDoh_id.BackColor = vbWhite
   mskDoh_id.enabled = True
   opt1.value = True
   If mskDoh_id.enabled Then mskDoh_id.SetFocus
   
   MycmdSaveClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSaveClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdSaveClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not MycmdDelete_Click Then mLock.UnlockUI: If mskDoh_id.enabled Then mskDoh_id.SetFocus: GoTo BEFORE_EXIT
   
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

Private Function MycmdDelete_Click() As Boolean
   On Error GoTo ErrHandle

   Dim sDetail As String
   '
   MycmdDelete_Click = False

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If DeleteData Then
      iMode = initial
      Call ClearField
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
   Else
      iMode = Ready
   End If
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   cmdPrintPolicy.enabled = cmdPrint.enabled

   MycmdDelete_Click = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
   On Error GoTo ErrHandle

   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim sDOH_ID As String
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgDetail As String
   DeleteData = False

   sDOH_ID = mDoh_ID

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CENTER_FLAG", org_center) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_DelEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Dim fmtStyle As JSFormatStyle
   'grid 2
   
   Call Grid_Init_Default(GridRent, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าเช่า", 1, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชีอัตราค่าเช่า", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทบัญชีอัตราค่าเช่า", 2, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ช่วงการปรับอัตราค่าเช่า (เดือน)", 2, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ปัจจุบัน", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตราค่าเช่าปัจจุบัน", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 1", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 2", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 3", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 4", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 5", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 6", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 7", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 8", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 9", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 10", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 11", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 12", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 13", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 14", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 15", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 16", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 17", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 18", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 19", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 20", 1, jgexAlignRight)

   m_TotalWidth = 8

   Call CrateGrid(GridRent, m_GXColumns, m_TotalWidth + 1)
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridRent, mArray, , False)

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

   Set fmtStyle = GridRent.FormatStyles.Add(CONST_COL_NAME & "1")
   fmtStyle.BackColor = &HF1E0CD
   
   GridRent.Columns(CONST_RATE_CURR_STEP_NO + 1).CellStyle = CONST_COL_NAME & "1"
   GridRent.Columns(CONST_RATE_CURR_AMT + 1).CellStyle = CONST_COL_NAME & "1"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid2()
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Dim fmtStyle As JSFormatStyle

   'grid 2
   
   Call Grid_Init_Default(GridRent2, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าเช่า", 1, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชีอัตราค่าเช่า", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทบัญชีอัตราค่าเช่า", 2, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ช่วงการปรับอัตราค่าเช่า (เดือน)", 2, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ปัจจุบัน", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตราค่าเช่าปัจจุบัน", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 1", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 2", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 3", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 4", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 5", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 6", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 7", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 8", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 9", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 10", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 11", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 12", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 13", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 14", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 15", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 16", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 17", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 18", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 19", 1, jgexAlignRight)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 20", 1, jgexAlignRight)

   m_TotalWidth = 8

   Call CrateGrid(GridRent2, m_GXColumns, m_TotalWidth + 1)
   
   Call mArray2.init(CONST_COL_COUNT)
   Call mGridEX2.InitObject(GridRent2, mArray2, , False)

   mGridEX2.AutoSortColumn = False
   mGridEX2.NotColumnResize = True

   Set fmtStyle = GridRent2.FormatStyles.Add(CONST_COL_NAME & "2")
   fmtStyle.BackColor = &HF1E0CD

   GridRent2.Columns(CONST_RATE_CURR_STEP_NO + 1).CellStyle = CONST_COL_NAME & "2"
   GridRent2.Columns(CONST_RATE_CURR_AMT + 1).CellStyle = CONST_COL_NAME & "2"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   Err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
End Sub

Private Function LoadCboProvince() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(1) As String
   Dim i As Long

   LoadCboProvince = False
   cboProvince.Clear
   Erase mProvince
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", gSTATUS_OK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", gSTATUS_CANCEL) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_LstProvince", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   If Rowcount = 0 Then GoTo BEFORE_EXIT
   cboProvince.Clear
   Erase mProvince
   ReDim mProvince(Rowcount, 3) As String
   
   mProvince(i, 0) = ""
   mProvince(i, 1) = ""
   mProvince(i, 2) = ""
   mProvince(i, 3) = ""
   Call cboProvince.AddItem(pData(0))
   For i = 0 To Rowcount - 1
      mProvince(i + 1, 0) = SASDGetValue_Array(gSaSc, rcode, "PRV_ID", i)
      mProvince(i + 1, 1) = SASDGetValue_Array(gSaSc, rcode, "PRV_CODE", i)
      mProvince(i + 1, 2) = SASDGetValue_Array(gSaSc, rcode, "STATUS", i)
      mProvince(i + 1, 3) = SASDGetValue_Array(gSaSc, rcode, "PRV_NAME", i)
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "PRV_NAME", i)
      Call cboProvince.AddItem(pData(0), i + 1)
   Next i
   LoadCboProvince = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboProvince")
   Err.Raise gErrhandler.LastErrNo, "LoadCboProvince", gErrhandler.LastErrMsg
End Function

Private Function LoadCboCar_id() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(1) As String
   Dim i As Long

   LoadCboCar_id = False
   cboCar_id.Clear
   Erase mCar_id
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
 
   If Not CallService(gSaSc, "E1_LstRegisterType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   If Rowcount = 0 Then GoTo BEFORE_EXIT

   ReDim mCar_id(Rowcount - 1, 3) As String
   For i = 0 To Rowcount - 1
      mCar_id(i, 0) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_ID", i)
      mCar_id(i, 1) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_CODE", i)
      mCar_id(i, 2) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_NAME", i)
      mCar_id(i, 3) = SASDGetValue_Array(gSaSc, rcode, "REG_GROUP", i)
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_NAME", i)
      Call cboCar_id.AddItem(mCar_id(i, 1) & " " & pData(0), i)
   Next i
   LoadCboCar_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboCar_id")
   Err.Raise gErrhandler.LastErrNo, "LoadCboCar_id", gErrhandler.LastErrMsg
End Function

Private Function CboCar_id_intoText(ByRef sData As String, Optional isRequest As Boolean = True) As String
   On Error GoTo ErrHandle

   Dim i As Long

   If cboCar_id.ListCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   If isRequest Then
      For i = 0 To UBound(mCar_id)
         If mCar_id(i, 0) = sData Then
            CboCar_id_intoText = mCar_id(i, 2)
            cboCar_id.listindex = i
            GoTo BEFORE_EXIT
         End If
      Next i
      CboCar_id_intoText = sData
      cboCar_id.listindex = -1
   Else
      CboCar_id_intoText = mCar_id(sData, 0)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckcboMoneyintoText")
   Err.Raise gErrhandler.LastErrNo, "CheckcboMoneyintoText", gErrhandler.LastErrMsg
End Function

Private Function LoadCboLicenseType()
   On Error GoTo ErrHandle

   cboLicenseType.Clear
   cboLicenseType.AddItem "ก"
   cboLicenseType.AddItem "11"
   cboLicenseType.AddItem "1ก"
   cboLicenseType.AddItem "กก"
   cboLicenseType.AddItem "1กก"
   cboLicenseType.AddItem "กกก"
   cboLicenseType.AddItem "-"

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboLicenseType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboLicenseType", gErrhandler.LastErrMsg
End Function

Private Function CboRend_intoText(ByRef sData As String, Optional isRequest As Boolean = True) As String
   On Error GoTo ErrHandle

   Dim i As Long

   If cboRent.ListCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   If isRequest Then
      For i = 0 To UBound(mCboRent)
         If mCboRent(i, 0) = sData Then
            CboRend_intoText = mCboRent(i, 1)
            cboRent.listindex = i
            GoTo BEFORE_EXIT
         End If
      Next i
      CboRend_intoText = sData
      cboRent.listindex = -1
   Else
      CboRend_intoText = mCboRent(sData)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckcboMoneyintoText")
   Err.Raise gErrhandler.LastErrNo, "CheckcboMoneyintoText", gErrhandler.LastErrMsg
End Function

Private Sub SetEnabled(pEnable As Boolean)
   On Error GoTo ErrHandle

   Dim obj As control

   iMode = initial
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   cmdPrintPolicy.enabled = cmdPrint.enabled
   
   For Each obj In Controls
      If TypeOf obj Is textbox Then
         obj.enabled = pEnable
      ElseIf TypeOf obj Is CommandButton Then
         If obj.name = "cmdDate" Then
            'Ignore
         Else
            obj.enabled = pEnable
         End If
      ElseIf TypeOf obj Is ComboBox Then
         obj.enabled = pEnable
      ElseIf TypeOf obj Is CommandButton Then
         obj.enabled = pEnable
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.enabled = pEnable
      ElseIf TypeOf obj Is Frame Then
         obj.enabled = pEnable
      End If
   Next
  
   cmdExit.enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabled")
   Err.Raise gErrhandler.LastErrNo, "SetEnabled", gErrhandler.LastErrMsg
End Sub

Private Function SetCombo() As Boolean
   On Error GoTo ErrHandle

   SetCombo = False

   Call AddTaxDate(Me) 'งวดภาษี
   Call LoadCboProvince
   Call LoadCboRent
   Call LoadCboCar_id
   Call LoadCboReason
   Call LoadCboInsurType
   Call LoadCboSetType
   Call LoadCboLicenseType
   Call LoadDataTask
   Call stbDetail.Click_Tab(0)
   
   cboObtainEquip.AddItem CBO_OBTAIN_I
   cboObtainEquip.AddItem CBO_OBTAIN_U
   
   SetCombo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCombo")
   Err.Raise gErrhandler.LastErrNo, "SetCombo", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRent_id() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sEng_id As String
   Dim sRent_id As String
   Dim sOk As String

   LoadDataRent_id = False

   sEng_id = Trim$(txtEng_id.Text)
   sRent_id = Trim$(txtRent_id.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRent_id) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   '  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label72.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูลกลุ่มค่าเช่าไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลกลุ่มค่าเช่าเป็นสถานะยกเลิกใช้งาน" _
         , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      txtRent_name.Text = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   End If

   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim pCode As String
   Dim pMsg As String
   Dim sData As String
   Dim sDoh_No As String
   Dim pMsgDetail As String

   InsertData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not Input_AddVarData(pSASD) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_InsEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
    
   Call uploadFile
   
   sDoh_No = ""
   sDoh_No = gSaSc.SASDGetValue(rcode, "DOH_NO")
   mskDoh_id.Text = Format_DohId(sDoh_No)
   sDoh_No = Format_Machine(Replace(sDoh_No, Mid(sDoh_No, 3, 5), ""))
   
   txtSave.Text = gSaSc.SASDGetValue(rcode, "REC_QTY")             ' จำนวนเครื่องจักรที่บันทึกไปแล้ว
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER") ' ผู้สร้าง
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")) ' วันที่สร้าง
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER") ' ผู้ปรับปรุง
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")) ' วันที่ปรับปรุง
  
   Call GetResMsg(0, "เพิ่มข้อมูลเรียบร้อยแล้ว" & vbNewLine & "ได้หมายเลขเครื่องจักรกลเลขที่ " & sDoh_No, , vbInformation, MSG_TITLE_INFORMATION)
   txtNum_car.Text = ""
   
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function Input_AddVarData(ByVal pSASD As Long) As Boolean
   On Error GoTo ErrHandle

   Dim sDoh_No As String: Dim sEQ_CON_ID As String
   Dim sRENT_GROUP_CODE As String: Dim sRENT_COND_CODE As String
   Dim sOWNER_ORG_ID As String: Dim sCHECK_CODE As String
   Dim sREG_TYPE_ID As String: Dim sLICENSE_NUM As String
   Dim sLICENSE_PROVINCE_ID As String: Dim sCHASSIS_NUM As String
   Dim sCHASSIS_POS As String: Dim sENGINE_NUM As String
   Dim sENGINE_POS As String: Dim sENGINE_CUR_NUM As String
   Dim sREMARK As String
   Dim sTAX_MONTH As String
   Dim sLICENSE_DATE As String: Dim i As Long
   Dim sFormat As String: Dim intLenght As Integer
   Dim tmpPage As Long: Dim sLicenseType As String
   Dim sTaskCode As String
   Dim sStopDate As String
   Dim sLifeDOH As String: Dim sLifeMOF As String
   
   Input_AddVarData = False
   
   tmpPage = getTabActive
   If tmpPage = -1 Then GoTo BEFORE_EXIT
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = mConstMachineFormat14
      intLenght = 9
   Else 'นอกเงินทุน
      sFormat = mConstMachineFormat13
      intLenght = 8
   End If
   
   If mskDoh_id.Text = sFormat Then
      sDoh_No = ""
   Else
      sDoh_No = Trim$(Format_DohId(mskDoh_id, False))
   End If
   
   sEQ_CON_ID = Trim$(mEQ_CON_ID)
   sRENT_GROUP_CODE = Trim$(txtRent_id.Text)
'   sLifeDOH = Trim$(txtOld_Doh.Text)
'   sLifeMOF = Trim$(txtOld.Text)
   
   sRENT_COND_CODE = Trim$(mCboRent(cboRent.listindex, 0))
   
   sOWNER_ORG_ID = Trim$(mORG_ID)
   sLicenseType = GetLicenseTypeCode
   sREG_TYPE_ID = Trim$(CboCar_id_intoText(cboCar_id.listindex, False))
   sCHASSIS_NUM = Trim$(txtNum_car.Text)
   sCHASSIS_POS = Trim$(txtPosition_car.Text)
   
   sENGINE_NUM = Trim$(txtNum_motor.Text)  'Insert num กับ  cur_num  คือตัวเดียวกัน
   sENGINE_POS = Trim$(txtPosition_motor.Text)
   sENGINE_CUR_NUM = sENGINE_NUM
   If Trim$(txtNum_motor_first.Text) <> "" Then
      sENGINE_CUR_NUM = Trim$(txtNum_motor_first.Text)
   End If
   sLICENSE_NUM = Trim$(txtCar_id.Text)

   'Parinya 07/07/2004
   Call stbDetail.Click_Tab(0)
   
   If cboProvince.Text <> "" Then
      For i = 0 To cboProvince.ListCount - 1
         If cboProvince.Text = mProvince(i, 3) Then
            sLICENSE_PROVINCE_ID = mProvince(i, 0)
            Exit For
         Else
            sLICENSE_PROVINCE_ID = EQUIP.licenseProvinceId
         End If
      Next i
   Else
      sLICENSE_PROVINCE_ID = ""
   End If
   
   sREMARK = Trim$(txtRemark.Text)
   
   sTAX_MONTH = CThaiLongToMonthNumber(cboTax_Date.Text)
   sLICENSE_DATE = ""
   If mskDate(mCONST_LICENSE_DATE).Text <> gConstMskDate Then
      sLICENSE_DATE = DateDMY2YMD(mskDate(mCONST_LICENSE_DATE).Text)           'วันที่จดทะเบียน
   End If
   
   EQUIP.replDohId = mReplDohId
   EQUIP.DohIdFrom = mFromDohId
   
   'M  SERVICE_OPTION O = มีหมายเลขรหัสกรมแล้วN = กำหนดหมายเลขรหัสกรมใหม่
   EQUIP.enMakeCode = Trim$(txtEnMake_id.Text)
   EQUIP.enModel = Trim$(txtModel_Motor.Text)
   EQUIP.horsePower = Trim$(txtHorsePower.Text)
   EQUIP.color = Trim$(txtCar_Colour.Text)
   Call stbDetail.Click_Tab(0)
   Select Case cboObtainEquip.Text
      Case CBO_OBTAIN_I: EQUIP.flagObtainEquip = "I"
      Case CBO_OBTAIN_U: EQUIP.flagObtainEquip = "U"
   End Select

   If Trim$(mskDohNo.Text) <> gConstMachineFormat9 Then
      EQUIP.replDohNo = Trim$(mskDohNo.Text)
   Else
      EQUIP.replDohNo = ""
   End If
   EQUIP.replDohYear = Trim$(txtReplDohYear.Text)
   
   Call stbDetail.Click_Tab(5 - AdjTabIndex)
   
   If cboSetType.Text <> "" Then
      For i = 0 To cboSetType.ListCount - 1
         If cboSetType.Text = mCboSetType(i, 1) Then
            EQUIP.eqSetTypeCode = mCboSetType(i, 0)
            Exit For
         Else
            EQUIP.eqSetTypeCode = EQUIP.eqSetTypeCode
         End If
      Next i
   Else
      EQUIP.eqSetTypeCode = ""
   End If

   EQUIP.auditYearRemark = Trim$(txtAuditYearRemark.Text)
   EQUIP.auditBetweenRemark = Trim$(txtAuditBetweenRemark.Text)
   
   If mskDate(CD_REG_EXP_DATE).Text <> gConstMskDate Then
      EQUIP.regExpDate = mskDate(CD_REG_EXP_DATE).Text         'วันที่จดทะเบียน
   Else
      EQUIP.regExpDate = ""
   End If
   Call stbDetail.Click_Tab(5 - AdjTabIndex)
   
   If GetListIndexByText(cboReason) >= 0 Then
      EQUIP.regReasonCode = Trim$(mCboReason(cboReason.listindex, 0))
   Else
      EQUIP.regReasonCode = ""
   End If
   
   EQUIP.insurLawNo = Trim$(txtInsurLawNo.Text)
   stbDetail.Click_Tab 5 - AdjTabIndex
   
   If cboInsurLawType.Text <> "" Then
      For i = 0 To cboInsurLawType.ListCount - 1
         If cboInsurLawType.Text = mCboInsurLawType(i, CONST_INSUR_NAME) Then
            EQUIP.insurLawPriceCode = mCboInsurLawType(i, CONST_INSUR_CODE)
            Exit For
         End If
      Next i
   Else
      EQUIP.insurLawPriceCode = ""
   End If

   EQUIP.insurLawPrice = Format_Number(txtInsurLawPrice.Text, , False)
   EQUIP.insurLawCopCode = mINSUR_LAW_COP_CODE
   
   If EQUIP.insurLawFileId <> mInsurLawFileId Then
      EQUIP.insurLawFileId = mInsurLawFileId
   End If
   
   EQUIP.insurClsNo = Trim$(txtInsurClsNo.Text)
   
   If cboInsurClsType.Text <> "" Then
      For i = 0 To cboInsurClsType.ListCount - 1
         If cboInsurClsType.Text = mCboInsurClsType(i, CONST_INSUR_NAME) Then
            EQUIP.insurClsPriceCode = mCboInsurClsType(i, CONST_INSUR_CODE)
            Exit For
         End If
      Next i
   Else
      EQUIP.insurClsPriceCode = ""
   End If

   EQUIP.insurClsPrice = Format_Number(txtInsurClsPrice.Text, , False)
   EQUIP.insurClsCopCode = mINSUR_CLS_COP_CODE
   
   If EQUIP.insurClsFileId <> mInsurClsFileId Then
      EQUIP.insurClsFileId = mInsurClsFileId
   End If
   
   If optInsurCls1.value Then
      EQUIP.insurClsType = OPT_CLS_TYPE_1
   ElseIf optInsurCls2.value Then
      EQUIP.insurClsType = OPT_CLS_TYPE_2
   ElseIf optInsurCls3.value Then
      EQUIP.insurClsType = OPT_CLS_TYPE_3
   ElseIf optInsurCls4.value Then
      EQUIP.insurClsType = OPT_CLS_TYPE_3_PLUS
   End If
   
   EQUIP.insurLawEffDate = ""
   If mskDate(CD_INSUR_LAW_EFF_DATE).Text <> gConstMskDate Then
      EQUIP.insurLawEffDate = DateDMY2YMD(mskDate(CD_INSUR_LAW_EFF_DATE).Text)         'วันที่จดทะเบียน
   End If
   
   EQUIP.insurLawExpDate = ""
   If mskDate(CD_INSUR_LAW_EXP_DATE).Text <> gConstMskDate Then
      EQUIP.insurLawExpDate = DateDMY2YMD(mskDate(CD_INSUR_LAW_EXP_DATE).Text)        'วันที่จดทะเบียน
   End If
   
   EQUIP.insurClsEffDate = ""
   If mskDate(CD_INSUR_CLS_EFF_DATE).Text <> gConstMskDate Then
      EQUIP.insurClsEffDate = DateDMY2YMD(mskDate(CD_INSUR_CLS_EFF_DATE).Text)       'วันที่จดทะเบียน
   End If
   
   EQUIP.insurClsExpDate = ""
   If mskDate(CD_INSUR_CLS_EXP_DATE).Text <> gConstMskDate Then
      EQUIP.insurClsExpDate = DateDMY2YMD(mskDate(CD_INSUR_CLS_EXP_DATE).Text)       'วันที่จดทะเบียน
   End If
  
   EQUIP.ownerOrgId = mORG_ID
   
   EQUIP.DohNoFrom = Trim$(mskDohNoFrom.Text)
   EQUIP.capacity = Trim$(txtCapacity.Text)

   If GetListIndexByText(cboTask) >= 0 Then
      sTaskCode = mTask(GetListIndexByText(cboTask), CONST_TASK_CODE)
   ElseIf cboTask.Text <> "" Then
      sTaskCode = EQUIP.taskCode
   End If
   
   If mskStopDate.Text <> gConstMskDate Then
      sStopDate = DateDMY2YMD(mskStopDate.Text)           'วันที่หยุดใช้งาน
   End If
   
   If EQUIP.registerFileId <> mRegisterFileId Then
      EQUIP.registerFileId = mRegisterFileId
   End If
   
   If EQUIP.GpsFileID <> mGpsFileId Then
      EQUIP.GpsFileID = mGpsFileId
   End If
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TASK_CODE", sTaskCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_TYPE", sLicenseType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MAKE_CODE", EQUIP.enMakeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MODEL", EQUIP.enModel) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HORSE_POWER", EQUIP.horsePower) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COLOR", EQUIP.color) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_OBTAIN_EQUIP", EQUIP.flagObtainEquip) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPL_DOH_ID", mReplDohId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REPL_DOH_YEAR", EQUIP.replDohYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_SET_TYPE_CODE", EQUIP.eqSetTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_YEAR_REMARK", EQUIP.auditYearRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_BETWEEN_REMARK", EQUIP.auditBetweenRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_STATUS", EQUIP.regStatus) Then GoTo BEFORE_EXIT
   If mskDate(CD_REG_EXP_DATE).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "REG_EXP_DATE", DateDMY2YMD(EQUIP.regExpDate)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "REG_REASON_CODE", EQUIP.regReasonCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_LAW_NO", EQUIP.insurLawNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_LAW_EFF_DATE", EQUIP.insurLawEffDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_LAW_EXP_DATE", EQUIP.insurLawExpDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_LAW_PRICE_CODE", EQUIP.insurLawPriceCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_LAW_PRICE", EQUIP.insurLawPrice) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_LAW_COP_CODE", EQUIP.insurLawCopCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_LAW_FILE_ID", EQUIP.insurLawFileId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS_NO", EQUIP.insurClsNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS_EFF_DATE", EQUIP.insurClsEffDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS_EXP_DATE", EQUIP.insurClsExpDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS_PRICE_CODE", EQUIP.insurClsPriceCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS_PRICE", EQUIP.insurClsPrice) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS_COP_CODE", EQUIP.insurClsCopCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS_FILE_ID", EQUIP.insurClsFileId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_CLS_TYPE", EQUIP.insurClsType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REPL_DOH_ID", EQUIP.replDohId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ENGINE_CUR_DOH_ID", EQUIP.DohIdFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CAPACITY", EQUIP.capacity) Then GoTo BEFORE_EXIT
   
   If Trim$(sDoh_No) = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "N") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "O") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_ID", sEQ_CON_ID) Then GoTo BEFORE_EXIT
  
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRENT_GROUP_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_COND_CODE", sRENT_COND_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OWNER_ORG_ID", sOWNER_ORG_ID) Then GoTo BEFORE_EXIT
   If Trim$(sCHECK_CODE) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "CHECK_CODE", sCHECK_CODE) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "REG_TYPE_ID", sREG_TYPE_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHASSIS_NUM", sCHASSIS_NUM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHASSIS_POS", sCHASSIS_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ENGINE_NUM", sENGINE_NUM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ENGINE_POS", sENGINE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ENGINE_CUR_NUM", sENGINE_CUR_NUM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_NUM", sLICENSE_NUM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_PRV_ID", sLICENSE_PROVINCE_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   
   'If Not SASDAddVar(gSaSc, pSASD, "EN_MAKE_CODE", txtMake_id.Text) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "EN_MODEL", txtModel_Motor.Text) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "COLOR", txtCar_Colour.Text) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "TAX_MONTH", sTAX_MONTH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_DATE", sLICENSE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CENTER_FLAG", org_center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STOP_USE_DATE", sStopDate) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REGISTER_FILE_ID", EQUIP.registerFileId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GPS_FILE_ID", EQUIP.GpsFileID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CENTER_FLAG", org_center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STOP_USE_DATE", sStopDate) Then GoTo BEFORE_EXIT
   
      
   Input_AddVarData = True
   If tmpPage >= 4 Then tmpPage = tmpPage - AdjTabIndex
   Call stbDetail.Click_Tab(tmpPage)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_AddVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_AddVarData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim pCode As String
   Dim pMsg As String
   Dim sData As String
   Dim sDOH_ID As String: Dim sRENT_GROUP_CODE As String
   Dim sRENT_COND_CODE As String: Dim sCHECK_CODE As String
   Dim sREG_TYPE_ID As String: Dim sLICENSE_NUM As String
   Dim sLICENSE_PROVINCE_ID As String: Dim sCHASSIS_NUM As String
   Dim sCHASSIS_POS As String: Dim sENGINE_NUM As String
   Dim sENGINE_POS As String: Dim sENGINE_CUR_NUM As String
   Dim sENGINE_NUM_FIRST As String
   Dim sREMARK As String
   Dim sTAX_MONTH As String
   Dim sLICENSE_DATE As String

   Dim pMsgDetail As String
   UpdateData = False

   pSASD = gSaSc.SASDAlloc
   If Not Input_AddVarData(pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", EQUIP.DOHID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Call uploadFile
   
   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Sub uploadFile()
On Error GoTo ErrHandle
   Dim fullPathFileName As String
 
   fullPathFileName = Replace(mInsurLawFilePath & "\" & mInsurLawFileName, "\\", "\")
   If mInsurLawFilemode = fAdd Then
      If mInsurLawFileId <> "" Then
         Call AddImage_ToSever(fullPathFileName, mInsurLawFileId, gSmtisConnectType.Insure)
      End If
   ElseIf mInsurLawFilemode = fEdit Then
      If mInsurLawFileId <> "" Then
         Call ReplaceFile_ToSever(fullPathFileName, mInsurLawFileId, EQUIP.insurLawFileId, gSmtisConnectType.Insure)
      End If
   ElseIf mInsurLawFilemode = fDelete Then
      If mOldInsurLawFileId <> "" Then
         Call DeleteFile(mOldInsurLawFileId, gSmtisConnectType.Insure)
      End If
   End If
   
   fullPathFileName = Replace(mInsurClsFilePath & "\" & mInsurClsFileName, "\\", "\")
   If mInsurClsFilemode = fAdd Then
      If mInsurClsFileId <> "" Then
         Call AddImage_ToSever(fullPathFileName, mInsurClsFileId, gSmtisConnectType.Insure)
      End If
   ElseIf mInsurClsFilemode = fEdit Then
      If mInsurClsFileId <> "" Then
         Call ReplaceFile_ToSever(fullPathFileName, mInsurClsFileId, EQUIP.insurClsFileId, gSmtisConnectType.Insure)
      End If
   ElseIf mInsurClsFilemode = fDelete Then
      If mInsurClsFileId <> "" Then
         Call DeleteFile(mOldInsurClsFileId, gSmtisConnectType.Insure)
      End If
   End If
   
   fullPathFileName = Replace(mRegisterFilePath & "\" & mRegisterFileName, "\\", "\")
   If mRegisterFilemode = fAdd Then
      If mRegisterFileId <> "" Then
         Call AddImage_ToSever(fullPathFileName, mRegisterFileId, gSmtisConnectType.Register)
      End If
   ElseIf mRegisterFilemode = fEdit Then
      If mRegisterFileId <> "" Then
         Call ReplaceFile_ToSever(fullPathFileName, mRegisterFileId, EQUIP.registerFileId, gSmtisConnectType.Register)
      End If
   ElseIf mRegisterFilemode = fDelete Then
      If mRegisterFileId <> "" Then
         Call DeleteFile(mOldRegisterFileId, gSmtisConnectType.Register)
      End If
   End If

   fullPathFileName = Replace(mGpsFilePath & "\" & mGpsFileName, "\\", "\")
   If mGpsFilemode = fAdd Then
      If mGpsFileId <> "" Then
         Call AddImage_ToSever(fullPathFileName, mGpsFileId, gSmtisConnectType.Gps)
      End If
   ElseIf mGpsFilemode = fEdit Then
      If mGpsFileId <> "" Then
         Call ReplaceFile_ToSever(fullPathFileName, mGpsFileId, mOldGpsFileId, gSmtisConnectType.Gps)
      End If
   ElseIf mGpsFilemode = fDelete Then
      If mOldGpsFileId <> "" Then
         Call DeleteFile(mOldGpsFileId, gSmtisConnectType.Gps)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "uploadFile")
   Err.Raise gErrhandler.LastErrNo, "uploadFile", gErrhandler.LastErrMsg
End Sub

Private Function LoadCboSetType() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(1) As String
   Dim i As Long
   Dim lCols As Long
   Dim bEOF As Boolean
   Dim lng_Code As Long
   Dim lng_Name As Long
   Dim lng_STATUS As Long
   Dim out_Code As String
   Dim out_Name As String
   Dim out_status As String

   LoadCboSetType = False
   Rowcount = 1
   Erase mCboSetType
   ReDim mCboSetType(Rowcount - 1, 1) As String
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstEquipSetType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   If Rowcount = 0 Then GoTo BEFORE_EXIT
   out_Code = SASDGetValue(gSaSc, rcode, "EQ_SET_TYPE_CODE")
   out_Name = SASDGetValue(gSaSc, rcode, "EQ_SET_TYPE_NAME")
   out_status = SASDGetValue(gSaSc, rcode, "STATUS")
   mLock.UnlockUI
   Call stbDetail.Click_Tab(0)
   cboSetType.Clear

   ReDim mCboSetType(Rowcount - 1, 1) As String
   lng_Code = 1
   lng_Name = 1
   lng_STATUS = 1
   For i = 0 To Rowcount - 1
      mCboSetType(i, 0) = GetParam(out_Code, lng_Code, bEOF)
      mCboSetType(i, 1) = GetParam(out_Name, lng_Name, bEOF)
      sData = GetParam(out_status, lng_STATUS, bEOF)
      If sData = "Y" Then Call cboSetType.AddItem(mCboSetType(i, 1))
      If bEOF Then Exit For
   Next i
   
   LoadCboSetType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboSetType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboSetType", gErrhandler.LastErrMsg
End Function

Private Function LoadCboReason() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(1) As String
   Dim i As Long
   Dim lCols As Long
   Dim bEOF As Boolean
   Dim lng_Code As Long
   Dim lng_Name As Long
   Dim out_Code As String
   Dim out_Name As String

   LoadCboReason = False
   pSASD = gSaSc.SASDAlloc
   Rowcount = 1
   Erase mCboReason
   ReDim mCboReason(Rowcount - 1, 1) As String
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstNotRegisterReason", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , True) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   If Rowcount = 0 Then GoTo BEFORE_EXIT
   
   ReDim mCboReason(Rowcount - 1, 1) As String
   mLock.UnlockUI
   Call stbDetail.Click_Tab(4 - AdjTabIndex)
   cboReason.Clear

   out_Code = SASDGetValue(gSaSc, rcode, "REG_REASON_CODE")
   out_Name = SASDGetValue(gSaSc, rcode, "REG_REASON_NAME")
     
   lng_Code = 1
   lng_Name = 1
   For i = 0 To Rowcount - 1

      mCboReason(i, 0) = GetParam(out_Code, lng_Code, bEOF)
      mCboReason(i, 1) = GetParam(out_Name, lng_Name, bEOF)
      Call cboReason.AddItem(mCboReason(i, 1))
      If bEOF Then Exit For
   Next i
                   
   LoadCboReason = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboReason")
   Err.Raise gErrhandler.LastErrNo, "LoadCboReason", gErrhandler.LastErrMsg
End Function

Private Function LoadCboInsurType() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(1) As String
   Dim i As Long
   Dim Index As Long
   Dim lCols As Long
   Dim bEOF As Boolean
   Dim lng_Code As Long
   Dim lng_Name As Long
   Dim lng_Price As Long
   Dim lng_price1 As Long
   Dim lng_price2 As Long
   Dim lng_price3 As Long
   Dim lng_price3plus As Long
   Dim lng_STATUS As Long
   Dim lng_group As Long

   Dim out_Code As String
   Dim out_Name As String
   Dim out_Price As String
   Dim out_price1 As String
   Dim out_price2 As String
   Dim out_price3 As String
   Dim out_price3plus As String
   Dim out_status As String
   Dim out_group As String

   Dim tmpName As String

   LoadCboInsurType = False
   pSASD = gSaSc.SASDAlloc
   Rowcount = 1
   
   Erase mCboInsurLawType
   ReDim mCboInsurLawType(Rowcount - 1, 2) As String
   
   Erase mCboInsurClsType
   ReDim mCboInsurClsType(Rowcount - 1, 5) As String
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstInsurPrice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   If Rowcount = 0 Then GoTo BEFORE_EXIT
   
   out_Code = SASDGetValue(gSaSc, rcode, "INSUR_PRICE_CODE")
   out_Name = SASDGetValue(gSaSc, rcode, "INSUR_PRICE_NAME")
   out_group = SASDGetValue(gSaSc, rcode, "INSUR_GRP_NAME")
   
   out_Price = SASDGetValue(gSaSc, rcode, "INSUR_LAW_PRICE")
   out_price1 = SASDGetValue(gSaSc, rcode, "INSUR_CLS1_PRICE")
   out_price2 = SASDGetValue(gSaSc, rcode, "INSUR_CLS2_PRICE")
   out_price3 = SASDGetValue(gSaSc, rcode, "INSUR_CLS3_PRICE")
   out_price3plus = SASDGetValue(gSaSc, rcode, "INSUR_CLS3_PRICE_PLUS")
   
   out_status = SASDGetValue(gSaSc, rcode, "STATUS")
   
   mLock.UnlockUI
   Call stbDetail.Click_Tab(5 - AdjTabIndex)
   cboInsurClsType.Clear
   cboInsurLawType.Clear
   
   Erase mCboInsurLawType
   ReDim mCboInsurLawType(Rowcount - 1, 2) As String
   
   Erase mCboInsurClsType
   ReDim mCboInsurClsType(Rowcount - 1, 5) As String

   lng_Code = 1
   lng_Name = 1
   lng_STATUS = 1
   lng_Price = 1
   lng_price1 = 1
   lng_price2 = 1
   lng_price3 = 1
   lng_price3plus = 1
   lng_group = 1
   Index = 0
   For i = 0 To Rowcount - 1
      
      mCboInsurLawType(Index, CONST_INSUR_CODE) = GetParam(out_Code, lng_Code, bEOF)
      mCboInsurLawType(Index, CONST_INSUR_NAME) = GetParam(out_Name, lng_Name, bEOF)
      tmpName = GetParam(out_group, lng_group, bEOF)
      mCboInsurLawType(Index, CONST_INSUR_NAME) = mCboInsurLawType(Index, CONST_INSUR_NAME) & " (" & tmpName & ")"
      
      mCboInsurClsType(Index, CONST_INSUR_CODE) = mCboInsurLawType(Index, CONST_INSUR_CODE)
      mCboInsurClsType(Index, CONST_INSUR_NAME) = mCboInsurLawType(Index, CONST_INSUR_NAME)
      
      mCboInsurLawType(Index, CONST_INSUR_PRICE) = Format_Number(GetParam(out_Price, lng_Price, bEOF))
      mCboInsurClsType(Index, CONST_INSUR_PRICE_1) = Format_Number(GetParam(out_price1, lng_price1, bEOF))
      mCboInsurClsType(Index, CONST_INSUR_PRICE_2) = Format_Number(GetParam(out_price2, lng_price2, bEOF))
      mCboInsurClsType(Index, CONST_INSUR_PRICE_3) = Format_Number(GetParam(out_price3, lng_price3, bEOF))
      mCboInsurClsType(Index, CONST_INSUR_PRICE_3_PLUS) = Format_Number(GetParam(out_price3plus, lng_price3plus, bEOF))
      
      sData = GetParam(out_status, lng_STATUS, bEOF)
      If sData = "Y" Then Call cboInsurLawType.AddItem(mCboInsurLawType(Index, CONST_INSUR_NAME))
      If sData = "Y" Then Call cboInsurClsType.AddItem(mCboInsurClsType(Index, CONST_INSUR_NAME))
      If sData = "Y" Then Index = Index + 1
NEXT_LOOP:
   Next i
                   
   LoadCboInsurType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboInsurType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboInsurType", gErrhandler.LastErrMsg
End Function

Private Function LoadCboRent() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(1) As String
   Dim i As Long

   LoadCboRent = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E2_LstRentCond", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)
   If Rowcount = 0 Then GoTo BEFORE_EXIT
   cboRent.Clear
   Erase mCboRent
   ReDim mCboRent(Rowcount - 1, 1) As String
   For i = 0 To Rowcount - 1
      mCboRent(i, 0) = SASDGetValue_Array(gSaSc, rcode, "RENT_COND_CODE", i)
      mCboRent(i, 1) = SASDGetValue_Array(gSaSc, rcode, "RENT_COND_NAME", i)
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "RENT_COND_NAME", i)
      Call cboRent.AddItem(pData(0), i)
   Next i
   LoadCboRent = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboRent")
   Err.Raise gErrhandler.LastErrNo, "LoadCboRent", gErrhandler.LastErrMsg
End Function

Private Function Validate_MskDoh_id(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
   On Error GoTo ErrHandle

   Dim sFormat As String
   Dim intLenght As Integer
 
   Validate_MskDoh_id = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = mConstMachineFormat14
      intLenght = 14
   Else 'นอกเงินทุน
      sFormat = mConstMachineFormat13
      intLenght = 13
   End If
   
   If Not isRequire Then
      If MskEd.Text = sFormat Then Validate_MskDoh_id = True: GoTo BEFORE_EXIT
   Else
      If MskEd.Text = sFormat Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < intLenght Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Validate_MskDoh_id = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_MskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "Validate_MskDoh_id", gErrhandler.LastErrMsg
End Function

Private Sub FindDataInComBo(ByVal pData As String)
   On Error GoTo ErrHandle

   Dim i As Long
   Dim strlen As Long

   strlen = Len(pData)

   '      For i = 0 To cboRent.ListCount - 1
   '         If cboRent.Text = cboRent.List(i) Then
   '            cboRent.Text = mCboRent(cboRent.ListIndex)
   '               Exit For
   '         End If
   '      Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindDataInComBo")
   Err.Raise gErrhandler.LastErrNo, "FindDataInComBo", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
   On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function FillData() As Boolean
   On Error GoTo ErrHandle

   Dim i As Long
   Dim tmp As String
   
   FillData = False
   
   mDoh_ID = EQUIP.DOHID

   'mskDoh_id.Text = Equip.eqDohNo
   mEQ_CON_ID = EQUIP.eqConId
   
   txtCon_no.Text = EQUIP.eqConNo
   txtReceiptOrder.Text = EQUIP.receiptOrder
   txtReceiptDate.Text = EQUIP.receiptDate
   mskDate(CD_DOC_DATE).Text = ThaiDate(EQUIP.docDate)
   txtSave.Text = EQUIP.recQTY
   txtSaveAll.Text = EQUIP.Quantity
   ' = Equip.ownerOrgId
   MskOrg_id.Text = EQUIP.ownerOrgCode
   txtOrg_name.Text = EQUIP.ownerOrgName
   ' = Equip.rentOrgId
   txtLocation_rent.Text = EQUIP.rentOrgCode
   txtLocation_rent_name.Text = EQUIP.rentOrgName
   txtRent_id.Text = EQUIP.RentGroupCode
   txtRent_name.Text = EQUIP.RentGroupName
   
   If EQUIP.renterCode <> gConstOrgFormat Then
      txtRenterCode.Text = EQUIP.renterCode
      txtRenterName.Text = EQUIP.renterName
   Else
      txtRenterCode.Text = "-"
      txtRenterName.Text = "-"
   End If
      
   txtCondition_no.Text = EQUIP.eqIndId
   Select Case EQUIP.eqIndId
      Case gEqind.Notuse: txtCondition_name.Text = gEqind.Notuse_name
      Case gEqind.Decay: txtCondition_name.Text = gEqind.VaryDecay_name
      Case gEqind.Enough: txtCondition_name.Text = gEqind.Enough_name
      Case gEqind.Good: txtCondition_name.Text = gEqind.Good_name
      Case gEqind.VeryGood: txtCondition_name.Text = gEqind.VeryGood_name
   End Select
   
   cboRent.Text = EQUIP.rentCondName

   txtStatus_code.Text = EQUIP.eqStatus

   txtStatus_eng.Text = EQUIP.eqStatusName
   
   '    = Equip.eqIndId
   '    = Equip.eqIndAbbr

   ' Equip.budgetEquipType
     
   txtEng_id.Text = EQUIP.EQTypeCode
   txtEng_name.Text = EQUIP.eqTypeName
   
   txtCap_id.Text = EQUIP.eqCapCode
   txtCap_name.Text = EQUIP.eqCapName
   txtMake_id.Text = EQUIP.eqMakeCode
   txtMake_name.Text = EQUIP.eqMakeName
   txtModel_id.Text = EQUIP.eqModelCode
   txtModel_name.Text = EQUIP.eqModelName
   txtEnMake_id.Text = EQUIP.enMakeCode
   
   txtEnMake_name.Text = EQUIP.enMakeName
   txtModel_Motor.Text = EQUIP.enModel
   '
   '    = Equip.ecoLifeMof
   '    = Equip.cost
   '    = Equip.checkCode
   '    = Equip.disposalDate
   For i = 0 To UBound(mCboSetType)
      If mCboSetType(i, 0) = EQUIP.eqSetTypeCode Then cboSetType.Text = mCboSetType(i, 1)
   Next i
   
   'If cboSetType.Text = "" Then cboSetType.Text = EQUIP.eqSetTypeName
   cboSetType.listindex = modCombo.CheckListIndexByText(cboSetType, EQUIP.eqSetTypeName)

   txtCapacity.Text = EQUIP.capacity

   '    = Equip.eqSetTypeCode
   '    = Equip.eqSetTypeName
   
   Select Case EQUIP.flagObtainEquip
      Case "I": cboObtainEquip.Text = CBO_OBTAIN_I
      Case "U": cboObtainEquip.Text = CBO_OBTAIN_U
         mskDohNo.enabled = True
         cmdDoh_no.enabled = True
         txtReplDohYear.enabled = True
         txtReplDohYear.Locked = False
   End Select
   
   mReplDohId = EQUIP.replDohId
   mFromDohId = EQUIP.DohIdFrom
   
   If EQUIP.replDohNo <> "" Then mskDohNo.Text = Format_Machine(EQUIP.replDohNo)
   If EQUIP.DohNoFrom <> "" Then
      mskDohNoFrom.Text = Format_Machine(EQUIP.DohNoFrom)
      chkOldDoh.value = vbChecked
   End If
   txtReplDohYear.Text = EQUIP.replDohYear
   txtCar_Colour.Text = EQUIP.color
   txtHorsePower.Text = EQUIP.horsePower
   txtPower_id.Text = EQUIP.enTypeCode
   txtPower_name.Text = EQUIP.enTypeName
   
   txtCar_id.Text = EQUIP.LicenseNum
   txtShowLicenseNum.Text = EQUIP.LicenseNum
   
   'cboProvince
   '    = Equip.licenseProvinceId
   '    = Equip.prvCode
   '    = Equip.prvName
   txtNum_car.Text = EQUIP.ChassisNum
   txtPosition_car.Text = EQUIP.chassisPos
   txtNum_motor.Text = EQUIP.EngineNum
   txtNum_motor_first.Text = EQUIP.engineCurNum
   If EQUIP.EngineNum <> EQUIP.engineCurNum Then mskDohNoFrom.enabled = True: cmdDohNoFrom.enabled = True
   txtPosition_motor.Text = EQUIP.enginePos
    
   '    = Equip.imageId
   '    = Equip.imageType
   If EQUIP.dimWidth <> "" Then txtSize(0).Text = Format_Number(EQUIP.dimWidth, 0)
   If EQUIP.dimLength <> "" Then txtSize(1).Text = Format_Number(EQUIP.dimLength, 0)
   If EQUIP.dimHeight <> "" Then txtSize(2).Text = Format_Number(EQUIP.dimHeight, 0)
   
   If EQUIP.weight <> "" Then txtWidth_car(0).Text = Format_Number(EQUIP.weight, 0)
   If EQUIP.playLoad <> "" Then txtWidth_car(1).Text = Format_Number(EQUIP.playLoad, 0)
   If EQUIP.playLoad <> "" Then txtWidth_total_car.Text = Format_Number(EQUIP.grossWT, 0)
   
   txtYear_Produce.Text = EQUIP.MFGYear
   txtCountry_Produce.Text = EQUIP.pcCountry
   
'   รอ Service โยนออกมา
   txtOld_Doh.Text = EQUIP.ecoLifeIn
   txtOld.Text = EQUIP.ecoLifeMof
   txtCar_Detail.Text = EQUIP.accessory
   txtRemark.Text = EQUIP.Remark
   txtAuditYearRemark.Text = EQUIP.auditYearRemark
   txtAuditBetweenRemark.Text = EQUIP.auditBetweenRemark
   txtReceipt_no.Text = EQUIP.partRequestNo
   '  = Equip.eqMoneyTypeCode
   txtTypeMoney.Text = EQUIP.eqMoneyTypeName
   ' = Equip.refTypeCode
   txtRef_type.Text = EQUIP.refTypeName
   txtWarrantyEffDate.Text = ThaiDate(EQUIP.warrantyEffDate)
   txtWarrantyExpDate.Text = ThaiDate(EQUIP.warrantyExpDate)
   If EQUIP.lubWarrantyEffDate <> "" Then txtWARRANTY_EFF_DATE.Text = ThaiDate(EQUIP.lubWarrantyEffDate)
   If EQUIP.lubWarrantyExpDate <> "" Then txtWARRANTY_EXP_DATE.Text = ThaiDate(EQUIP.lubWarrantyExpDate)
   txtLubWarrantyMeter.Text = EQUIP.lubWarrantyMeter
   txtAfterServiceRemark.Text = EQUIP.afterServiceRemark
   txtWarrentyRemark.Text = EQUIP.warrantyRemark
   txtVendor_name.Text = EQUIP.supDonName
   txtVendor_add.Text = EQUIP.supDonAddr
   txtDealer_name.Text = EQUIP.dealerName
   txtDealer_add.Text = EQUIP.dealerAddr
   cboTax_Date.Text = EQUIP.taxmonth
   mREG_TYPE_ID = EQUIP.regTypeId
   If EQUIP.licenseDate <> "" Then mskDate(CD_LICENSE_DATE).Text = ThaiDate(EQUIP.licenseDate)
   cboCar_id.Text = EQUIP.regTypeName
   '    = Equip.regTypeName
   
   If EQUIP.regExpDate <> "" Then
      mskDate(CD_REG_EXP_DATE).Text = ThaiDate(EQUIP.regExpDate)
            
      If ValidateDateFromTo(mskDate(CD_REG_EXP_DATE).Text, currDate, "", "", False, False) Then
         cboReason.enabled = True
      Else
         cboReason.enabled = False
      End If
      
   Else
      cboReason.enabled = False
   End If
   
   '23/06/2555
   If EQUIP.disposalDate <> "" Then
      tmp = ThaiDate(EQUIP.disposalDate)
      If Len(tmp) = 10 Then
         mskDispDate.Text = tmp
      Else
         mskDispDate.Text = gConstMskDate
      End If
   Else
      mskDispDate.Text = gConstMskDate
   End If

   If EQUIP.stopUseDate <> "" Then
      mskStopDate.Text = ThaiDate(EQUIP.stopUseDate)
      chkStop.value = 1
   Else
      mskStopDate.Text = gConstMskDate
      chkStop.value = 0
   End If
   
   '    = Equip.regReasonCode
   cboReason.Text = EQUIP.regReasonName
   txtInsurLawNo.Text = EQUIP.insurLawNo
   If EQUIP.insurLawEffDate <> "" Then mskDate(CD_INSUR_LAW_EFF_DATE) = ThaiDate(EQUIP.insurLawEffDate)
   If EQUIP.insurLawExpDate <> "" Then mskDate(CD_INSUR_LAW_EXP_DATE) = ThaiDate(EQUIP.insurLawExpDate)
   '= Equip.insurLawPriceCode
   cboInsurLawType.Text = EQUIP.insurLawPriceName
   txtInsurLawPrice.Text = Format_Number(EQUIP.insurLawPrice)
   mInsurLawFileId = EQUIP.insurLawFileId
               
   If cboInsurLawType.ListCount <> 0 Then
      For i = 0 To UBound(mCboInsurLawType)
         If mCboInsurLawType(i, 0) = EQUIP.insurLawPriceCode And EQUIP.insurLawPriceCode <> "" Then
            cboInsurLawType.Text = mCboInsurLawType(i, 1)
            Exit For
         End If
      Next i
      If cboInsurLawType.Text = "" Then cboInsurLawType.Text = EQUIP.insurLawPriceName
   End If
   
   ' =
   txtInsurLawCop.Text = EQUIP.insurLawCopName
   mINSUR_LAW_COP_CODE = EQUIP.insurLawCopCode
    
   '  = Equip.insurClsType
   txtInsurClsNo.Text = EQUIP.insurClsNo
   If EQUIP.insurClsEffDate <> "" Then mskDate(CD_INSUR_CLS_EFF_DATE) = ThaiDate(EQUIP.insurClsEffDate)
   If EQUIP.insurClsExpDate <> "" Then mskDate(CD_INSUR_CLS_EXP_DATE) = ThaiDate(EQUIP.insurClsExpDate)
   ' = Equip.insurClsPriceCode
   cboInsurClsType.Text = EQUIP.insurClsPriceName
   txtInsurClsPrice.Text = Format_Number(EQUIP.insurClsPrice)
            
   If cboInsurClsType.ListCount <> 0 Then
      For i = 0 To UBound(mCboInsurClsType)
         If mCboInsurClsType(i, 0) = EQUIP.insurClsPriceCode And EQUIP.insurClsPriceCode <> "" Then
            cboInsurClsType.Text = mCboInsurClsType(i, 1)
            Exit For
         End If
      Next i
      If cboInsurClsType.Text = "" Then cboInsurClsType.Text = EQUIP.insurClsPriceName
   End If
    
   mInsurClsFileId = EQUIP.insurClsFileId
   txtInsurClsCop.Text = EQUIP.insurClsCopName
   mINSUR_CLS_COP_CODE = EQUIP.insurClsCopCode
    
   mLICENSE_PRV_ID = EQUIP.licenseProvinceId
   cboProvince.Text = EQUIP.PrvName

   If EQUIP.insurClsType = OPT_CLS_TYPE_1 Then
      optInsurCls1.value = True
   ElseIf EQUIP.insurClsType = OPT_CLS_TYPE_2 Then
      optInsurCls2.value = True
   ElseIf EQUIP.insurClsType = OPT_CLS_TYPE_3 Then
      optInsurCls3.value = True
   ElseIf EQUIP.insurClsType = OPT_CLS_TYPE_3_PLUS Then
      optInsurCls4.value = True
   Else
      optInsurCls1.value = True
   End If
   
   txtCon_no.tag = txtCon_no.Text
   
   If cboObtainEquip.Text = CBO_OBTAIN_U Then
      mskDohNo.enabled = True
      cmdDoh_no.enabled = True
      txtReplDohYear.enabled = True
      txtReplDohYear.Locked = False
   Else
      mskDohNo.enabled = False
      cmdDoh_no.enabled = False
      txtReplDohYear.enabled = False
      txtReplDohYear.Locked = True
   End If
   
   'cboTask.Text = EQUIP.taskName

   cboTask.listindex = modCombo.CheckListIndexByText(cboTask, EQUIP.taskName)
   
   mskDohNo.enabled = False
   cmdDoh_no.enabled = False
   txtReplDohYear.enabled = False
   
   cboLicenseType.Text = GetLicenseTypeDesc
   
   mRegisterFileId = EQUIP.registerFileId
   mGpsFileId = EQUIP.GpsFileID
   
   FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid3()
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   'grid 3
   '
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่พร้อมใช้งาน / พร้อมโอน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าการปรับปรุงสภาพ (บาท)", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งานที่เพิ่มขึ้น(ปี)", 2, jgexAlignRight)

   m_TotalWidth = 8

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth + 1)

   Call mArray3.init(CONST_OVERHAUL_COL_COUNT)
   Call mGridEX3.InitObject(grdData, mArray3, , False)

   grdData.Columns(1).Width = 810
   grdData.Columns(2).Width = 2435
   grdData.Columns(3).Width = 2460
   grdData.Columns(4).Width = 2460

   mGridEX3.AutoSortColumn = False
   mGridEX3.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   Err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
End Sub

Private Function ValidateDoh() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sDOH_ID As String
   Dim aData(1) As String
   ValidateDoh = False

   If mskDohNo.Text = gConstMachineFormat9 Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label34.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDohNo.enabled Then
         Call stbDetail.Click_Tab(0)
         mskDohNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtReplDohYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReplDohYear.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtReplDohYear.enabled Then
         Call stbDetail.Click_Tab(0)
         txtReplDohYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   sDOH_ID = Format_Machine(mskDohNo, False)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", org_center) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, pSASD, rcode, , , "") Then GoTo BEFORE_EXIT

   'Check data
   If rcode <> 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขเครื่องจักรกล", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDohNo.enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateDoh = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataDoh")
   Err.Raise gErrhandler.LastErrNo, "LoadDataDoh", gErrhandler.LastErrMsg
End Function

Private Function SelectFile(ByRef path As String) As String
   On Error GoTo ErrHandle

   SelectFile = ""
   exportToPdf.CancelError = True
   On Error GoTo CANCEL_ERROR

   exportToPdf.FileName = ""
   exportToPdf.DialogTitle = "ระบุชื่อ File"
   exportToPdf.InitDir = gAppPathReport
   exportToPdf.DefaultExt = "pdf"
   exportToPdf.Flags = cdlOFNOverwritePrompt
   exportToPdf.Filter = FilterPic
   exportToPdf.FilterIndex = 1
   exportToPdf.ShowSave

   SelectFile = exportToPdf.FileName
   
   path = Mid$(SelectFile, 1, InStrRev(SelectFile, "\") - 1)
   SelectFile = Mid$(SelectFile, InStrRev(SelectFile, "\") + 1, Len(SelectFile))
   
CANCEL_ERROR:

BEFORE_EXIT:
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Function

Private Function getTabActive() As Long
   On Error GoTo ErrHandle

   'mLock.UnlockUI
   getTabActive = -1
   
   If fraMachineDetail.Visible Then
      getTabActive = 0
   ElseIf fraPro_Car.Visible Then
      getTabActive = 1
   ElseIf fraAdd_Cus.Visible Then
      getTabActive = 2
   ElseIf fraRate_Rent.Visible Then
      getTabActive = 3
   ElseIf frmTax.Visible Then
      getTabActive = 4
   ElseIf frmInsurancePolicy.Visible Then
      getTabActive = 5
   ElseIf fraUpgrade.Visible Then
      getTabActive = 6
   End If

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getTabActive")
   Err.Raise gErrhandler.LastErrNo, "getTabActive", gErrhandler.LastErrMsg
End Function

Private Function AddImage_ToSever(ByVal sFileName As String, ByVal FileID As Long, ByVal connectType As gSmtisConnectType) As Boolean
   On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Set mSmtis = New clsSmtis

   AddImage_ToSever = False
   
   If Not mSmtis.Connect(frmGhost.SmarTISc1, connectType) Then GoTo BEFORE_EXIT
   If Not mSmtis.SendFile(frmGhost.SmarTISc1, sFileName, FileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(frmGhost.SmarTISc1)

   AddImage_ToSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "AddImage_ToSever")
   Err.Raise gErrhandler.LastErrNo, "AddImage_ToSever", gErrhandler.LastErrMsg
End Function

Private Function DeleteFile(FileID As String, ByVal connectType As gSmtisConnectType) As Boolean
   On Error GoTo ErrHandle

   DeleteFile = False
   Dim mSmtis As clsSmtis
   Set mSmtis = New clsSmtis
      
   If Not mSmtis.Connect(frmGhost.SmarTISc1, connectType) Then GoTo BEFORE_EXIT
   If Not mSmtis.RemoveFile(frmGhost.SmarTISc1, FileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(frmGhost.SmarTISc1)
   
   DeleteFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteFile")
   Err.Raise gErrhandler.LastErrNo, "DeleteFile", gErrhandler.LastErrMsg
End Function

Private Function ReplaceFile_ToSever(ByVal sFileName As String, ByVal NewFileID As Long, ByVal OldFileID As Long, ByVal connectType As gSmtisConnectType) As Boolean
   On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Set mSmtis = New clsSmtis

   ReplaceFile_ToSever = False
   
   If Not mSmtis.Connect(frmGhost.SmarTISc1, connectType) Then GoTo BEFORE_EXIT
   If Not mSmtis.ReplaceFile(frmGhost.SmarTISc1, sFileName, NewFileID, OldFileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(frmGhost.SmarTISc1)

   ReplaceFile_ToSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceFile_ToSever")
   Err.Raise gErrhandler.LastErrNo, "ReplaceFile_ToSever", gErrhandler.LastErrMsg
End Function

Private Function RecvRegisterFile(FileID As String, path As String, FileName As String) As Boolean
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Dim ErrMsg As String
   
   Set mSmtis = New clsSmtis
   
   RecvRegisterFile = False
   
   If FileID <> "" Then
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Register) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, path & "\", FileName, FileID) Then
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
         Else
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   RecvRegisterFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RecvRegisterFile")
   Err.Raise gErrhandler.LastErrNo, "RecvRegisterFile", gErrhandler.LastErrMsg
End Function

Private Sub DeleteInsureFile(FileID As String)
   On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Dim ErrMsg As String
   Set mSmtis = New clsSmtis
   
   If FileID = "" Then GoTo BEFORE_EXIT
   
   If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Insure) Then
      If Not mSmtis.RemoveFile(frmGhost.SmarTISc1, FileID) Then GoTo BEFORE_EXIT
      Call mSmtis.DisConnect(frmGhost.SmarTISc1)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteInsureFile")
   Err.Raise gErrhandler.LastErrNo, "DeleteInsureFile", gErrhandler.LastErrMsg
End Sub

Private Function AnalizeLicenseType(LicenseNum As String, licenseType As String) As Boolean
   On Error GoTo ErrHandle

   AnalizeLicenseType = False
   Dim tmpstr As String
   
   Select Case licenseType
      Case "กกก"
         tmpstr = left$(LicenseNum, 1)
         If IsNumeric(tmpstr) Or tmpstr = " " Then GoTo BEFORE_EXIT
         tmpstr = Mid$(LicenseNum, 2, 1)
         If IsNumeric(tmpstr) Or tmpstr = " " Then GoTo BEFORE_EXIT
         tmpstr = Mid$(LicenseNum, 3, 1)
         If IsNumeric(tmpstr) Or tmpstr = " " Then GoTo BEFORE_EXIT
      Case "1กก"
         tmpstr = left$(LicenseNum, 1)
         If Not IsNumeric(tmpstr) Then GoTo BEFORE_EXIT
         tmpstr = Mid$(LicenseNum, 2, 1)
         If IsNumeric(tmpstr) Or tmpstr = " " Then GoTo BEFORE_EXIT
         tmpstr = Mid$(LicenseNum, 3, 1)
         If IsNumeric(tmpstr) Or tmpstr = " " Then GoTo BEFORE_EXIT
      Case "กก"
         tmpstr = left$(LicenseNum, 1)
         If IsNumeric(tmpstr) Or tmpstr = " " Then GoTo BEFORE_EXIT
         tmpstr = Mid$(LicenseNum, 2, 1)
         If IsNumeric(tmpstr) Or tmpstr = " " Then GoTo BEFORE_EXIT
      Case "1ก"
         tmpstr = left$(LicenseNum, 1)
         If Not IsNumeric(tmpstr) Then GoTo BEFORE_EXIT
         tmpstr = Mid$(LicenseNum, 2, 1)
         If IsNumeric(tmpstr) Or tmpstr = " " Then GoTo BEFORE_EXIT
      Case "11"
         tmpstr = left$(LicenseNum, 2)
         If Not IsNumeric(tmpstr) Then GoTo BEFORE_EXIT
      Case "ก"
         tmpstr = left$(LicenseNum, 1)
         If IsNumeric(tmpstr) Or tmpstr = " " Then GoTo BEFORE_EXIT
      Case "-"
         If LicenseNum = "" Then GoTo BEFORE_EXIT
   End Select
   
   AnalizeLicenseType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AnalizeLicenseType")
   Err.Raise gErrhandler.LastErrNo, "AnalizeLicenseType", gErrhandler.LastErrMsg
End Function

Private Function ValidateLicenseType() As Boolean
   On Error GoTo ErrHandle

   Dim tmpstr As String
   Dim licenseType As String
   Dim LicenseNum As String
   ValidateLicenseType = False
   LicenseNum = Trim$(txtCar_id.Text)
   licenseType = cboLicenseType.Text
   If Not AnalizeLicenseType(LicenseNum, licenseType) Then GoTo BEFORE_EXIT
   ValidateLicenseType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateLicenseType")
   Err.Raise gErrhandler.LastErrNo, "ValidateLicenseType", gErrhandler.LastErrMsg
End Function

Private Function GetLicenseTypeCode() As String
   On Error GoTo ErrHandle

   Select Case cboLicenseType.Text
      Case "ก": GetLicenseTypeCode = "01"
      Case "11": GetLicenseTypeCode = "02"
      Case "1ก": GetLicenseTypeCode = "03"
      Case "กก": GetLicenseTypeCode = "04"
      Case "1กก": GetLicenseTypeCode = "05"
      Case "กกก": GetLicenseTypeCode = "06"
      Case "-": GetLicenseTypeCode = "99"
      Case Else: GetLicenseTypeCode = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLicenseTypeCode")
   Err.Raise gErrhandler.LastErrNo, "GetLicenseTypeCode", gErrhandler.LastErrMsg
End Function

Private Function GetLicenseTypeDesc() As String
   On Error GoTo ErrHandle

   Select Case EQUIP.licenseType
      Case "01": GetLicenseTypeDesc = "ก"
      Case "02": GetLicenseTypeDesc = "11"
      Case "03": GetLicenseTypeDesc = "1ก"
      Case "04": GetLicenseTypeDesc = "กก"
      Case "05": GetLicenseTypeDesc = "1กก"
      Case "06": GetLicenseTypeDesc = "กกก"
      Case "99": GetLicenseTypeDesc = "-"
      Case Else: GetLicenseTypeDesc = "-"
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLicenseTypeCode")
   Err.Raise gErrhandler.LastErrNo, "GetLicenseTypeCode", gErrhandler.LastErrMsg
End Function

Private Function SelectFileImport(path As String) As String
   On Error GoTo ErrHandle

   exportToPdf.FileName = ""
   exportToPdf.DialogTitle = "ระบุชื่อ File"
   exportToPdf.InitDir = gAppPathReport
   exportToPdf.DefaultExt = "csv"
   exportToPdf.Flags = cdlOFNOverwritePrompt
   exportToPdf.Filter = "CSV (*.csv)|*.csv"
   exportToPdf.FilterIndex = 1
   exportToPdf.ShowOpen
   
   SelectFileImport = exportToPdf.FileName
      
   '   path = Mid$(SelectFileImport, 1, InStrRev(SelectFileImport, "\") - 1)
   '   SelectFileImport = Mid$(SelectFileImport, InStrRev(SelectFileImport, "\") + 1, Len(SelectFileImport))

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFileImpot")
   Err.Raise gErrhandler.LastErrNo, "SelectFileImpot", gErrhandler.LastErrMsg
End Function

Private Function CheckRegGroup() As String
   On Error GoTo ErrHandle
   
   Dim mDate As String
   Dim mYear As String
   
   If iMode <> Add Then GoTo BEFORE_EXIT
   If GetListIndexByText(cboCar_id) < 0 Then GoTo BEFORE_EXIT
   
   If mCar_id(GetListIndexByText(cboCar_id), 3) <> 1 Then GoTo BEFORE_EXIT
   '
   '      Private Const  = 1
   'Private Const CD_REG_EXP_DATE = 5
   If Validate_Date(mskDate(CD_LICENSE_DATE).Text, False, , , False, False) And mskDate(CD_LICENSE_DATE).Text <> gConstMskDate Then
      mDate = mskDate(CD_LICENSE_DATE).Text
      mYear = right$(mDate, 4)
      mskDate(CD_REG_EXP_DATE).Text = Mid$(mDate, 1, 6) & (val(mYear) + 1)
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckRegGroup")
   Err.Raise gErrhandler.LastErrNo, "CheckRegGroup", gErrhandler.LastErrMsg
End Function

Private Function LoadDataTask() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim cls As clsPipeData
   Dim i As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "E1_LstEquipTask", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_List(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Erase mTask
   ReDim mTask(Rowcount, 2) As String
   If Rowcount <= 0 Then GoTo BEFORE_EXIT
   
   Set cls = New clsPipeData
   
   Call cls.init(gSaSc, RowPipe, Rowcount, CONST_TASK_NAME + 1, rcode)
   
   For i = 0 To Rowcount - 1
      Call cls.SetValue(i, "RECORD")
      ReDim pData(CONST_TASK_NAME + 1) As String
      pData(CONST_TASK_CODE) = cls.GetValue(i)
      pData(CONST_TASK_NAME) = cls.GetValue(i)

      cboTask.AddItem pData(CONST_TASK_NAME)
      mTask(i, CONST_TASK_CODE) = pData(CONST_TASK_CODE)
      mTask(i, CONST_TASK_NAME) = pData(CONST_TASK_NAME)
   Next i

   LoadDataTask = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataTask")
   Err.Raise gErrhandler.LastErrNo, "LoadDataTask", gErrhandler.LastErrMsg
End Function

Private Function AdjTabIndex() As Long
   On Error GoTo ErrHandle
    
   AdjTabIndex = 0
   If gCurrBudgetEquipType <> gBudgetEquipType.NonGov_Code Then AdjTabIndex = 1
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AdjTabIndex")
   Err.Raise gErrhandler.LastErrNo, "AdjTabIndex", gErrhandler.LastErrMsg
End Function

