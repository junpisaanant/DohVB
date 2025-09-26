VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS225 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   11295
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   11295
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraReport 
      BackColor       =   &H00FFFFC0&
      Caption         =   "R218"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Index           =   13
      Left            =   4740
      TabIndex        =   370
      Tag             =   "fracon"
      Top             =   7290
      Width           =   2130
      Begin VB.ComboBox cboInvFlag 
         Height          =   315
         Left            =   1620
         Style           =   2  'Dropdown List
         TabIndex        =   394
         Top             =   1380
         Width           =   1815
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   7
         Left            =   2745
         Style           =   1  'Graphical
         TabIndex        =   375
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   16
         Left            =   2250
         TabIndex        =   377
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   4
         Left            =   2745
         Style           =   1  'Graphical
         TabIndex        =   373
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   16
         Left            =   2670
         TabIndex        =   371
         TabStop         =   0   'False
         Top             =   1020
         Width           =   2565
         _ExtentX        =   4524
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
         Index           =   4
         Left            =   1620
         TabIndex        =   372
         Top             =   300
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
         Index           =   7
         Left            =   1620
         TabIndex        =   374
         Top             =   660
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   16
         Left            =   1620
         TabIndex        =   376
         Top             =   1020
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         Height          =   195
         Index           =   5
         Left            =   1080
         TabIndex        =   395
         Top             =   1410
         Width           =   465
      End
      Begin VB.Label lblDate 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   7
         Left            =   1410
         TabIndex        =   380
         Top             =   660
         Width           =   195
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   16
         Left            =   345
         TabIndex        =   379
         Top             =   1020
         Width           =   1260
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   4
         Left            =   1290
         TabIndex        =   378
         Top             =   300
         Width           =   315
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFC0&
      Caption         =   "R217"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Index           =   12
      Left            =   6930
      TabIndex        =   352
      Tag             =   "fracon"
      Top             =   7260
      Width           =   2040
      Begin VB.CommandButton cmdDohNo 
         Caption         =   "..."
         Height          =   300
         Index           =   3
         Left            =   2895
         TabIndex        =   363
         TabStop         =   0   'False
         Top             =   1740
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   5
         Left            =   2775
         Style           =   1  'Graphical
         TabIndex        =   355
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   14
         Left            =   2280
         TabIndex        =   359
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   15
         Left            =   2280
         TabIndex        =   361
         TabStop         =   0   'False
         Top             =   1380
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   6
         Left            =   2790
         Style           =   1  'Graphical
         TabIndex        =   357
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   14
         Left            =   2700
         TabIndex        =   353
         TabStop         =   0   'False
         Top             =   1020
         Width           =   2445
         _ExtentX        =   4313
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
         Left            =   1650
         TabIndex        =   354
         Top             =   300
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
         Index           =   6
         Left            =   1650
         TabIndex        =   356
         Top             =   660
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   15
         Left            =   2700
         TabIndex        =   364
         TabStop         =   0   'False
         Top             =   1380
         Width           =   2445
         _ExtentX        =   4313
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   14
         Left            =   1650
         TabIndex        =   358
         Top             =   1020
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   15
         Left            =   1650
         TabIndex        =   360
         Top             =   1380
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDohNo 
         Height          =   300
         Index           =   3
         Left            =   1650
         TabIndex        =   362
         Top             =   1740
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDohNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   255
         Index           =   3
         Left            =   60
         TabIndex        =   369
         Top             =   1740
         Width           =   1575
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   5
         Left            =   1320
         TabIndex        =   368
         Top             =   300
         Width           =   315
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Index           =   14
         Left            =   375
         TabIndex        =   367
         Top             =   1020
         Width           =   1260
      End
      Begin VB.Label lblDate 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   6
         Left            =   1440
         TabIndex        =   366
         Top             =   660
         Width           =   195
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Index           =   15
         Left            =   1455
         TabIndex        =   365
         Top             =   1380
         Width           =   180
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00FFC0C0&
      Caption         =   "R204"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   990
      Index           =   10
      Left            =   9060
      TabIndex        =   317
      Tag             =   "fracon"
      Top             =   7230
      Width           =   1890
      Begin VB.CommandButton cmdEqType 
         Caption         =   "..."
         Height          =   300
         Index           =   16
         Left            =   2370
         Style           =   1  'Graphical
         TabIndex        =   326
         TabStop         =   0   'False
         Top             =   1380
         Width           =   375
      End
      Begin VB.CommandButton cmdEqType 
         Caption         =   "..."
         Height          =   300
         Index           =   15
         Left            =   2370
         TabIndex        =   328
         TabStop         =   0   'False
         Top             =   1740
         Width           =   375
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   9
         ItemData        =   "frmEMSS225.frx":0000
         Left            =   1650
         List            =   "frmEMSS225.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   323
         Top             =   1020
         Width           =   1425
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   8
         ItemData        =   "frmEMSS225.frx":0004
         Left            =   1650
         List            =   "frmEMSS225.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   321
         Top             =   660
         Width           =   1425
      End
      Begin EMS.SmartTextBox txtEqTypeCode 
         Height          =   315
         Index           =   15
         Left            =   1650
         TabIndex        =   327
         Top             =   1740
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtEqTypeName 
         Height          =   315
         Index           =   15
         Left            =   2775
         TabIndex        =   318
         TabStop         =   0   'False
         Top             =   1740
         Width           =   2340
         _ExtentX        =   4128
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
      Begin EMS.SmartTextBox txtEqTypeCode 
         Height          =   315
         Index           =   16
         Left            =   1650
         TabIndex        =   325
         Top             =   1380
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtEqTypeName 
         Height          =   315
         Index           =   16
         Left            =   2775
         TabIndex        =   319
         TabStop         =   0   'False
         Top             =   1380
         Width           =   2340
         _ExtentX        =   4128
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Index           =   18
         Left            =   1650
         TabIndex        =   320
         Top             =   300
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Index           =   19
         Left            =   3300
         TabIndex        =   322
         Top             =   660
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Index           =   21
         Left            =   3300
         TabIndex        =   324
         Top             =   1020
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin VB.Label lblEqType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   16
         Left            =   355
         TabIndex        =   335
         Top             =   1410
         Width           =   1250
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   18
         Left            =   690
         TabIndex        =   334
         Top             =   360
         Width           =   915
      End
      Begin VB.Label lblEqType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Index           =   15
         Left            =   600
         TabIndex        =   333
         Top             =   1800
         Width           =   1005
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   9
         Left            =   1170
         TabIndex        =   332
         Top             =   1050
         Width           =   435
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   8
         Left            =   1170
         TabIndex        =   331
         Top             =   690
         Width           =   435
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   19
         Left            =   2910
         TabIndex        =   330
         Top             =   690
         Width           =   345
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   21
         Left            =   3030
         TabIndex        =   329
         Top             =   1050
         Width           =   225
      End
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   405
      Left            =   10305
      TabIndex        =   393
      Top             =   6600
      Width           =   1410
   End
   Begin VB.CommandButton CmdPreview 
      Caption         =   "ตัวอย่างก่อนพิมพ์"
      Height          =   405
      Left            =   8640
      TabIndex        =   392
      Top             =   6600
      Width           =   1590
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   405
      Left            =   6240
      TabIndex        =   391
      Top             =   6600
      Width           =   1590
   End
   Begin MSComDlg.CommonDialog CmdDialog 
      Left            =   6390
      Top             =   6780
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame fraFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   600
      Left            =   0
      TabIndex        =   178
      Top             =   6480
      Width           =   6105
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   5400
         TabIndex        =   390
         TabStop         =   0   'False
         Top             =   165
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   165
         TabIndex        =   388
         Top             =   165
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1275
         TabIndex        =   389
         Top             =   165
         Width           =   4065
         _ExtentX        =   7170
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   4210752
         DisableBackColor=   16777215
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
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   0
      TabIndex        =   157
      Top             =   -120
      Width           =   11715
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0E0FF&
         Caption         =   "R214"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5485
         Index           =   9
         Left            =   6240
         TabIndex        =   156
         Tag             =   "fracon"
         Top             =   1080
         Width           =   5175
         Begin VB.CommandButton cmdDohNo 
            Caption         =   "..."
            Height          =   300
            Index           =   2
            Left            =   2925
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   3150
            Width           =   375
         End
         Begin VB.ComboBox cboMonth 
            Appearance      =   0  'Flat
            Height          =   315
            Index           =   13
            Left            =   3360
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   510
            Width           =   1300
         End
         Begin VB.ComboBox cboMonth 
            Appearance      =   0  'Flat
            Height          =   315
            Index           =   12
            Left            =   1680
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   510
            Width           =   1300
         End
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   6
            Left            =   2460
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   2160
            Width           =   375
         End
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   7
            Left            =   2460
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   2490
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   17
            Left            =   2460
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1500
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   18
            Left            =   2460
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1830
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   9
            Left            =   2460
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1170
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   8
            Left            =   2460
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   840
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   3
            Left            =   1680
            TabIndex        =   0
            Top             =   180
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   8
            Left            =   2880
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   840
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   9
            Left            =   2880
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   1170
            Width           =   1935
            _ExtentX        =   3413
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   8
            Left            =   1680
            TabIndex        =   3
            Top             =   840
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   9
            Left            =   1680
            TabIndex        =   6
            Top             =   1170
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   18
            Left            =   2880
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   1830
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   17
            Left            =   2880
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1500
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   18
            Left            =   1680
            TabIndex        =   12
            Top             =   1830
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   17
            Left            =   1680
            TabIndex        =   9
            Top             =   1500
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   7
            Left            =   2880
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   2490
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   6
            Left            =   2880
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   2160
            Width           =   1935
            _ExtentX        =   3413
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
         Begin EMS.SmartTextBox txtEqNum 
            Height          =   315
            Index           =   4
            Left            =   2880
            TabIndex        =   22
            Top             =   2820
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtEqNum 
            Height          =   315
            Index           =   3
            Left            =   1680
            TabIndex        =   21
            Top             =   2820
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   7
            Left            =   1680
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   2490
            Width           =   735
            _ExtentX        =   1296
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   6
            Left            =   1680
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   2160
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin MSMask.MaskEdBox mskDohNo 
            Height          =   300
            Index           =   2
            Left            =   1680
            TabIndex        =   23
            Top             =   3150
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYearR214 
            Height          =   315
            Left            =   1680
            TabIndex        =   25
            Top             =   3480
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Frame fraOrderR214 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แสดงรายงานตาม"
            Height          =   1645
            Left            =   90
            TabIndex        =   26
            Top             =   3780
            Width           =   4785
            Begin VB.ComboBox cboDataTypeR214 
               Height          =   315
               Left            =   1080
               Style           =   2  'Dropdown List
               TabIndex        =   409
               Top             =   1260
               Width           =   3525
            End
            Begin VB.ComboBox cboRenterType 
               Height          =   315
               Index           =   0
               Left            =   1080
               Style           =   2  'Dropdown List
               TabIndex        =   29
               Top             =   510
               Width           =   3525
            End
            Begin VB.OptionButton optServiceOption 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ผู้เช่า"
               Height          =   195
               Index           =   1
               Left            =   3030
               TabIndex        =   28
               Top             =   240
               Width           =   915
            End
            Begin VB.OptionButton optServiceOption 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ศูนย์เครื่องจักรกล"
               Height          =   195
               Index           =   0
               Left            =   1200
               TabIndex        =   27
               Top             =   240
               Width           =   1605
            End
            Begin EMS.SmartTextBox txtRenterName 
               Height          =   315
               Index           =   0
               Left            =   1080
               TabIndex        =   30
               Top             =   900
               Width           =   3495
               _ExtentX        =   6165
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
            Begin VB.Label lblDataTypeR214 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทข้อมูล"
               Height          =   195
               Left            =   30
               TabIndex        =   410
               Top             =   1320
               Width           =   975
            End
            Begin VB.Label lblRenterName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อผู้เช่า"
               Height          =   195
               Index           =   0
               Left            =   450
               TabIndex        =   351
               Top             =   960
               Width           =   555
            End
            Begin VB.Label lblRenterType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทผู้เช่า"
               Height          =   195
               Index           =   0
               Left            =   90
               TabIndex        =   350
               Top             =   570
               Width           =   915
            End
         End
         Begin VB.Label lblDohNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            Height          =   255
            Index           =   2
            Left            =   60
            TabIndex        =   349
            Top             =   3150
            Width           =   1575
         End
         Begin VB.Label lblYearR214 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี ค.ศ. ที่ผลิต"
            Height          =   255
            Left            =   660
            TabIndex        =   348
            Top             =   3480
            Width           =   975
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   13
            Left            =   3075
            TabIndex        =   347
            Top             =   510
            Width           =   180
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            Height          =   195
            Index           =   12
            Left            =   1215
            TabIndex        =   346
            Top             =   510
            Width           =   390
         End
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มเครื่องจักรกล"
            Height          =   255
            Index           =   6
            Left            =   360
            TabIndex        =   345
            Top             =   2160
            Width           =   1215
         End
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   7
            Left            =   1320
            TabIndex        =   344
            Top             =   2490
            Width           =   255
         End
         Begin VB.Label lblEqNum 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Running Number"
            Height          =   195
            Index           =   3
            Left            =   375
            TabIndex        =   343
            Top             =   2820
            Width           =   1200
         End
         Begin VB.Label lblEqNum 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   4
            Left            =   2595
            TabIndex        =   342
            Top             =   2820
            Width           =   180
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            Height          =   255
            Index           =   17
            Left            =   360
            TabIndex        =   341
            Top             =   1500
            Width           =   1215
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   18
            Left            =   1320
            TabIndex        =   340
            Top             =   1830
            Width           =   255
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   9
            Left            =   1455
            TabIndex        =   203
            Top             =   1170
            Width           =   180
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            Height          =   195
            Index           =   8
            Left            =   375
            TabIndex        =   202
            Top             =   840
            Width           =   1260
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   3
            Left            =   720
            TabIndex        =   204
            Top             =   180
            Width           =   915
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00FFC0C0&
         Caption         =   "R202"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1305
         Index           =   0
         Left            =   6210
         TabIndex        =   81
         Tag             =   "fracon"
         Top             =   5400
         Width           =   1650
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   11
            Left            =   2130
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   1740
            Width           =   375
         End
         Begin VB.Frame fraOrderR202 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แสดงรายงานตาม"
            Height          =   1875
            Left            =   120
            TabIndex        =   43
            Top             =   2100
            Width           =   5070
            Begin VB.ComboBox cboDataTypeR202 
               Height          =   315
               Left            =   1170
               Style           =   2  'Dropdown List
               TabIndex        =   48
               Top             =   1440
               Width           =   3555
            End
            Begin VB.ComboBox cboRenterType 
               Height          =   315
               Index           =   1
               Left            =   1170
               Style           =   2  'Dropdown List
               TabIndex        =   46
               Top             =   720
               Width           =   3135
            End
            Begin VB.OptionButton optRenter 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ผู้เช่า"
               Height          =   285
               Left            =   2340
               TabIndex        =   45
               Top             =   360
               Width           =   825
            End
            Begin VB.OptionButton optOrg 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ศูนย์เครื่องจักรกล"
               Height          =   285
               Left            =   315
               TabIndex        =   44
               Top             =   360
               Value           =   -1  'True
               Width           =   1635
            End
            Begin EMS.SmartTextBox txtName 
               Height          =   315
               Left            =   1170
               TabIndex        =   47
               Top             =   1080
               Width           =   3090
               _ExtentX        =   5450
               _ExtentY        =   556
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
            Begin VB.Label lblDataTypeR202 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทข้อมูล"
               Height          =   195
               Left            =   150
               TabIndex        =   408
               Top             =   1500
               Width           =   975
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ชื่อผู้เช่า"
               Height          =   195
               Left            =   585
               TabIndex        =   230
               Top             =   1095
               Width           =   555
            End
            Begin VB.Label Label1 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภทผู้เช่า"
               Height          =   195
               Left            =   225
               TabIndex        =   229
               Top             =   735
               Width           =   915
            End
         End
         Begin VB.CheckBox chkOrg_int 
            BackColor       =   &H00C0FFFF&
            Caption         =   "หน่วยงานภายในกรม"
            Height          =   255
            Left            =   2550
            TabIndex        =   32
            Top             =   300
            Visible         =   0   'False
            Width           =   1905
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   2
            ItemData        =   "frmEMSS225.frx":0008
            Left            =   1410
            List            =   "frmEMSS225.frx":000A
            Style           =   2  'Dropdown List
            TabIndex        =   33
            Top             =   660
            Width           =   1425
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   3
            ItemData        =   "frmEMSS225.frx":000C
            Left            =   1410
            List            =   "frmEMSS225.frx":000E
            Style           =   2  'Dropdown List
            TabIndex        =   35
            Top             =   1020
            Width           =   1425
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   10
            Left            =   2130
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   1380
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   5
            Left            =   1410
            TabIndex        =   31
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   10
            Left            =   2550
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   1380
            Width           =   2640
            _ExtentX        =   4657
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   10
            Left            =   1410
            TabIndex        =   37
            Top             =   1380
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   12
            Left            =   3360
            TabIndex        =   34
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   13
            Left            =   3360
            TabIndex        =   36
            Top             =   1020
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   11
            Left            =   2550
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   1740
            Width           =   2640
            _ExtentX        =   4657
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   11
            Left            =   1410
            TabIndex        =   40
            Top             =   1740
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   11
            Left            =   1185
            TabIndex        =   231
            Top             =   1740
            Width           =   180
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   2
            Left            =   930
            TabIndex        =   224
            Top             =   660
            Width           =   435
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   3
            Left            =   780
            TabIndex        =   223
            Top             =   1020
            Width           =   585
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   5
            Left            =   450
            TabIndex        =   222
            Top             =   300
            Width           =   915
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   10
            Left            =   105
            TabIndex        =   221
            Top             =   1350
            Width           =   1260
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   12
            Left            =   2970
            TabIndex        =   220
            Top             =   660
            Width           =   345
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   13
            Left            =   2970
            TabIndex        =   219
            Top             =   1020
            Width           =   345
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00FFFFC0&
         Caption         =   "R215, R216, R219"
         Height          =   1095
         Index           =   15
         Left            =   6180
         TabIndex        =   285
         Top             =   1050
         Width           =   1140
         Begin VB.Frame fraOrder 
            BackColor       =   &H00C0FFFF&
            Caption         =   "แสดงรายงานตาม"
            Height          =   1995
            Left            =   120
            TabIndex        =   308
            Top             =   2100
            Width           =   5115
            Begin EMS.SmartTextBox txtRenterCode 
               Height          =   315
               Left            =   1320
               TabIndex        =   401
               Top             =   1080
               Width           =   675
               _ExtentX        =   1191
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin VB.CommandButton cmdRenterCode 
               Caption         =   "..."
               Height          =   300
               Left            =   2030
               TabIndex        =   400
               TabStop         =   0   'False
               Top             =   1080
               Width           =   375
            End
            Begin VB.ComboBox cboDataType 
               Height          =   315
               Left            =   1320
               Style           =   2  'Dropdown List
               TabIndex        =   398
               Top             =   1440
               Width           =   3555
            End
            Begin EMS.SmartTextBox txtRenterName 
               Height          =   315
               Index           =   51
               Left            =   2430
               TabIndex        =   305
               Top             =   1080
               Width           =   2410
               _ExtentX        =   4260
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
            Begin VB.ComboBox cboRenterType 
               Height          =   315
               Index           =   51
               Left            =   1320
               Style           =   2  'Dropdown List
               TabIndex        =   304
               Top             =   720
               Width           =   3555
            End
            Begin VB.OptionButton rdbOrderBy 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ผู้เช่า"
               Height          =   375
               Index           =   1
               Left            =   3200
               TabIndex        =   303
               Top             =   330
               Width           =   735
            End
            Begin VB.OptionButton rdbOrderBy 
               BackColor       =   &H00C0FFFF&
               Caption         =   "เครื่องจักรกล"
               Height          =   375
               Index           =   0
               Left            =   1320
               TabIndex        =   302
               Top             =   330
               Width           =   1215
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "แยกตาม"
               Height          =   195
               Left            =   390
               TabIndex        =   399
               Top             =   420
               Width           =   825
            End
            Begin VB.Label lblDataType 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทข้อมูล"
               Height          =   195
               Left            =   240
               TabIndex        =   397
               Top             =   1500
               Width           =   975
            End
            Begin VB.Label lblRenterName 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อผู้เช่า"
               Height          =   255
               Index           =   51
               Left            =   600
               TabIndex        =   310
               Top             =   1080
               Width           =   615
            End
            Begin VB.Label lblRenterType 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทผู้เช่า"
               Height          =   255
               Index           =   51
               Left            =   240
               TabIndex        =   309
               Top             =   720
               Width           =   975
            End
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   54
            Left            =   3360
            TabIndex        =   297
            Top             =   1020
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   53
            Left            =   3360
            TabIndex        =   295
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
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
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   54
            Left            =   1410
            Style           =   2  'Dropdown List
            TabIndex        =   296
            Top             =   1020
            Width           =   1425
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   53
            Left            =   1410
            Style           =   2  'Dropdown List
            TabIndex        =   294
            Top             =   660
            Width           =   1425
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   54
            Left            =   2550
            TabIndex        =   307
            TabStop         =   0   'False
            Top             =   1740
            Width           =   2595
            _ExtentX        =   4577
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
            Index           =   53
            Left            =   2550
            TabIndex        =   306
            TabStop         =   0   'False
            Top             =   1380
            Width           =   2595
            _ExtentX        =   4577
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   54
            Left            =   2130
            TabIndex        =   301
            TabStop         =   0   'False
            Top             =   1710
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   53
            Left            =   2130
            TabIndex        =   299
            TabStop         =   0   'False
            Top             =   1380
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   54
            Left            =   1410
            TabIndex        =   300
            Top             =   1740
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   53
            Left            =   1410
            TabIndex        =   298
            Top             =   1380
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   52
            Left            =   1410
            TabIndex        =   293
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblLineR215 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "line"
            ForeColor       =   &H00008000&
            Height          =   195
            Index           =   5
            Left            =   5080
            TabIndex        =   407
            Top             =   2100
            Visible         =   0   'False
            Width           =   240
         End
         Begin VB.Label lblLineR215 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "line"
            ForeColor       =   &H00008000&
            Height          =   195
            Index           =   4
            Left            =   5080
            TabIndex        =   406
            Top             =   1740
            Visible         =   0   'False
            Width           =   240
         End
         Begin VB.Label lblLineR215 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "line"
            ForeColor       =   &H00008000&
            Height          =   195
            Index           =   3
            Left            =   5080
            TabIndex        =   405
            Top             =   1380
            Visible         =   0   'False
            Width           =   240
         End
         Begin VB.Label lblLineR215 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "line"
            ForeColor       =   &H00008000&
            Height          =   195
            Index           =   2
            Left            =   5080
            TabIndex        =   404
            Top             =   1020
            Visible         =   0   'False
            Width           =   240
         End
         Begin VB.Label lblLineR215 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "line"
            ForeColor       =   &H00008000&
            Height          =   195
            Index           =   1
            Left            =   5080
            TabIndex        =   403
            Top             =   660
            Visible         =   0   'False
            Width           =   240
         End
         Begin VB.Label lblLineR215 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "line"
            ForeColor       =   &H00008000&
            Height          =   195
            Index           =   0
            Left            =   5080
            TabIndex        =   402
            Top             =   330
            Visible         =   0   'False
            Width           =   240
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   255
            Index           =   54
            Left            =   2970
            TabIndex        =   292
            Top             =   1020
            Width           =   255
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   54
            Left            =   750
            TabIndex        =   291
            Top             =   1050
            Width           =   615
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   255
            Index           =   53
            Left            =   2970
            TabIndex        =   290
            Top             =   660
            Width           =   255
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            Height          =   255
            Index           =   53
            Left            =   840
            TabIndex        =   289
            Top             =   690
            Width           =   495
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   54
            Left            =   1080
            TabIndex        =   288
            Top             =   1740
            Width           =   255
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   53
            Left            =   0
            TabIndex        =   287
            Top             =   1380
            Width           =   1335
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   52
            Left            =   360
            TabIndex        =   286
            Top             =   330
            Width           =   975
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFC0&
         Caption         =   "R210"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   1065
         Index           =   6
         Left            =   6240
         TabIndex        =   153
         Tag             =   "fracon"
         Top             =   1080
         Width           =   1575
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   3
            Left            =   2490
            TabIndex        =   281
            TabStop         =   0   'False
            Top             =   1740
            Width           =   2145
            _ExtentX        =   3784
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   2
            Left            =   2490
            TabIndex        =   282
            TabStop         =   0   'False
            Top             =   1380
            Width           =   2145
            _ExtentX        =   3784
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   3
            Left            =   1350
            TabIndex        =   141
            TabStop         =   0   'False
            Top             =   1740
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   2
            Left            =   1350
            TabIndex        =   139
            TabStop         =   0   'False
            Top             =   1380
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            Enabled         =   0   'False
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
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   3
            Left            =   2070
            Style           =   1  'Graphical
            TabIndex        =   142
            TabStop         =   0   'False
            Top             =   1747
            Width           =   375
         End
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   2
            Left            =   2070
            Style           =   1  'Graphical
            TabIndex        =   140
            TabStop         =   0   'False
            Top             =   1387
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   6
            Left            =   2070
            Style           =   1  'Graphical
            TabIndex        =   136
            TabStop         =   0   'False
            Top             =   667
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   7
            Left            =   2070
            TabIndex        =   138
            TabStop         =   0   'False
            Top             =   1027
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   7
            Left            =   1350
            TabIndex        =   137
            Top             =   1020
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   7
            Left            =   2490
            TabIndex        =   172
            TabStop         =   0   'False
            Top             =   1020
            Width           =   2145
            _ExtentX        =   3784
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   6
            Left            =   1350
            TabIndex        =   135
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   6
            Left            =   2490
            TabIndex        =   175
            TabStop         =   0   'False
            Top             =   660
            Width           =   2145
            _ExtentX        =   3784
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   4
            Left            =   1350
            TabIndex        =   133
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   17
            Left            =   2490
            TabIndex        =   134
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   14
            Left            =   90
            TabIndex        =   284
            Top             =   1770
            Width           =   1215
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มเครื่องจักรกล"
            Height          =   195
            Index           =   13
            Left            =   90
            TabIndex        =   283
            Top             =   1410
            Width           =   1215
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   17
            Left            =   2100
            TabIndex        =   177
            Top             =   330
            Width           =   255
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   6
            Left            =   80
            TabIndex        =   176
            Top             =   700
            Width           =   1245
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   4
            Left            =   390
            TabIndex        =   174
            Top             =   330
            Width           =   915
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   7
            Left            =   90
            TabIndex        =   173
            Top             =   1050
            Width           =   1215
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFC0&
         Caption         =   "R209"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1275
         Index           =   5
         Left            =   7560
         TabIndex        =   152
         Tag             =   "fracon"
         Top             =   3240
         Width           =   1335
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   1
            Left            =   2070
            Style           =   1  'Graphical
            TabIndex        =   103
            TabStop         =   0   'False
            Top             =   2467
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   1
            Left            =   2475
            TabIndex        =   240
            TabStop         =   0   'False
            Top             =   2460
            Width           =   2535
            _ExtentX        =   4471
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   1
            Left            =   1370
            TabIndex        =   102
            TabStop         =   0   'False
            Top             =   2460
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   0
            Left            =   2475
            TabIndex        =   238
            TabStop         =   0   'False
            Top             =   2100
            Width           =   2535
            _ExtentX        =   4471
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
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   0
            Left            =   2070
            Style           =   1  'Graphical
            TabIndex        =   101
            TabStop         =   0   'False
            Top             =   2107
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   0
            Left            =   1370
            TabIndex        =   100
            TabStop         =   0   'False
            Top             =   2100
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   11
            Left            =   2475
            TabIndex        =   235
            TabStop         =   0   'False
            Top             =   1740
            Width           =   2535
            _ExtentX        =   4471
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   10
            Left            =   2475
            TabIndex        =   234
            TabStop         =   0   'False
            Top             =   1380
            Width           =   2535
            _ExtentX        =   4471
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   11
            Left            =   1370
            TabIndex        =   98
            Top             =   1740
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   10
            Left            =   1370
            TabIndex        =   96
            Top             =   1380
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   11
            Left            =   2070
            Style           =   1  'Graphical
            TabIndex        =   99
            TabStop         =   0   'False
            Top             =   1747
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   10
            Left            =   2070
            Style           =   1  'Graphical
            TabIndex        =   97
            TabStop         =   0   'False
            Top             =   1387
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   5
            Left            =   2070
            TabIndex        =   95
            TabStop         =   0   'False
            Top             =   1027
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   4
            Left            =   2070
            TabIndex        =   93
            TabStop         =   0   'False
            Top             =   667
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   0
            Left            =   1350
            TabIndex        =   90
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   16
            Left            =   2430
            TabIndex        =   91
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   4
            Left            =   2475
            TabIndex        =   205
            TabStop         =   0   'False
            Top             =   660
            Width           =   2535
            _ExtentX        =   4471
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   5
            Left            =   2475
            TabIndex        =   206
            TabStop         =   0   'False
            Top             =   1020
            Width           =   2535
            _ExtentX        =   4471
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   4
            Left            =   1370
            TabIndex        =   92
            Top             =   667
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   5
            Left            =   1370
            TabIndex        =   94
            Top             =   1027
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   1
            Left            =   405
            TabIndex        =   239
            Top             =   2490
            Width           =   915
         End
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มเครื่องจักรกล"
            Height          =   195
            Index           =   0
            Left            =   30
            TabIndex        =   237
            Top             =   2130
            Width           =   1290
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            Height          =   195
            Index           =   11
            Left            =   30
            TabIndex        =   233
            Top             =   1410
            Width           =   1290
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   10
            Left            =   405
            TabIndex        =   232
            Top             =   1770
            Width           =   915
         End
         Begin VB.Label lblYear 
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   16
            Left            =   2130
            TabIndex        =   210
            Top             =   330
            Width           =   255
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   405
            TabIndex        =   209
            Top             =   330
            Width           =   915
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   5
            Left            =   405
            TabIndex        =   208
            Top             =   1050
            Width           =   915
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            Height          =   195
            Index           =   4
            Left            =   30
            TabIndex        =   207
            Top             =   690
            Width           =   1290
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00FFC0C0&
         Caption         =   "R211"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Index           =   11
         Left            =   10290
         TabIndex        =   241
         Tag             =   "fracon"
         Top             =   3210
         Width           =   1290
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   52
            Left            =   3000
            TabIndex        =   280
            TabStop         =   0   'False
            Top             =   3240
            Width           =   2115
            _ExtentX        =   3731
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
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   51
            Left            =   3000
            TabIndex        =   279
            TabStop         =   0   'False
            Top             =   2880
            Width           =   2115
            _ExtentX        =   3731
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   52
            Left            =   3000
            TabIndex        =   278
            TabStop         =   0   'False
            Top             =   2520
            Width           =   2115
            _ExtentX        =   3731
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   51
            Left            =   3000
            TabIndex        =   277
            TabStop         =   0   'False
            Top             =   2160
            Width           =   2115
            _ExtentX        =   3731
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
            Index           =   52
            Left            =   3000
            TabIndex        =   276
            TabStop         =   0   'False
            Top             =   1800
            Width           =   2115
            _ExtentX        =   3731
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
            Index           =   51
            Left            =   3000
            TabIndex        =   275
            TabStop         =   0   'False
            Top             =   1440
            Width           =   2115
            _ExtentX        =   3731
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
         Begin VB.CommandButton cmdDohNo 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   3050
            TabIndex        =   260
            TabStop         =   0   'False
            Top             =   3960
            Width           =   375
         End
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   52
            Left            =   2580
            TabIndex        =   256
            TabStop         =   0   'False
            Top             =   3240
            Width           =   375
         End
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   51
            Left            =   2580
            TabIndex        =   254
            TabStop         =   0   'False
            Top             =   2880
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   52
            Left            =   2580
            TabIndex        =   252
            TabStop         =   0   'False
            Top             =   2520
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   51
            Left            =   2580
            TabIndex        =   250
            TabStop         =   0   'False
            Top             =   2160
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   52
            Left            =   2580
            TabIndex        =   248
            TabStop         =   0   'False
            Top             =   1800
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   51
            Left            =   2580
            TabIndex        =   246
            TabStop         =   0   'False
            Top             =   1440
            Width           =   375
         End
         Begin VB.ComboBox cboMonth 
            Appearance      =   0  'Flat
            Height          =   315
            Index           =   52
            Left            =   1800
            Style           =   2  'Dropdown List
            TabIndex        =   244
            Top             =   1080
            Width           =   2175
         End
         Begin VB.ComboBox cboMonth 
            Appearance      =   0  'Flat
            Height          =   315
            Index           =   51
            Left            =   1800
            Style           =   2  'Dropdown List
            TabIndex        =   243
            Top             =   720
            Width           =   2175
         End
         Begin MSMask.MaskEdBox mskDohNo 
            Height          =   300
            Index           =   0
            Left            =   1800
            TabIndex        =   259
            Top             =   3960
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   52
            Left            =   1800
            TabIndex        =   247
            Top             =   1800
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   51
            Left            =   1800
            TabIndex        =   245
            Top             =   1440
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYearR211 
            Height          =   315
            Left            =   1800
            TabIndex        =   261
            Top             =   4290
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtEqNum 
            Height          =   315
            Index           =   2
            Left            =   3000
            TabIndex        =   258
            Top             =   3600
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtEqNum 
            Height          =   315
            Index           =   1
            Left            =   1800
            TabIndex        =   257
            Top             =   3600
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   52
            Left            =   1800
            TabIndex        =   255
            TabStop         =   0   'False
            Top             =   3240
            Width           =   735
            _ExtentX        =   1296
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   51
            Left            =   1800
            TabIndex        =   253
            TabStop         =   0   'False
            Top             =   2880
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   52
            Left            =   1800
            TabIndex        =   251
            Top             =   2520
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   51
            Left            =   1800
            TabIndex        =   249
            Top             =   2160
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   51
            Left            =   1800
            TabIndex        =   242
            Top             =   360
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblYearR211 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี ค.ศ. ที่ผลิต"
            Height          =   255
            Left            =   720
            TabIndex        =   274
            Top             =   4320
            Width           =   975
         End
         Begin VB.Label lblDohNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   273
            Top             =   3960
            Width           =   1575
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   52
            Left            =   1080
            TabIndex        =   272
            Top             =   1110
            Width           =   615
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            Height          =   255
            Index           =   51
            Left            =   1200
            TabIndex        =   271
            Top             =   750
            Width           =   495
         End
         Begin VB.Label lblEqNum 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   2
            Left            =   2640
            TabIndex        =   270
            Top             =   3600
            Width           =   255
         End
         Begin VB.Label lblEqNum 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Running Number"
            Height          =   255
            Index           =   1
            Left            =   480
            TabIndex        =   269
            Top             =   3600
            Width           =   1215
         End
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   52
            Left            =   1440
            TabIndex        =   268
            Top             =   3240
            Width           =   255
         End
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มเครื่องจักรกล"
            Height          =   255
            Index           =   51
            Left            =   480
            TabIndex        =   267
            Top             =   2880
            Width           =   1215
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   52
            Left            =   1440
            TabIndex        =   266
            Top             =   2520
            Width           =   255
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            Height          =   255
            Index           =   51
            Left            =   480
            TabIndex        =   265
            Top             =   2160
            Width           =   1215
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   52
            Left            =   1440
            TabIndex        =   264
            Top             =   1800
            Width           =   255
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            Height          =   255
            Index           =   51
            Left            =   360
            TabIndex        =   263
            Top             =   1440
            Width           =   1335
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   51
            Left            =   720
            TabIndex        =   262
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00FFFFC0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Index           =   8
         Left            =   9000
         TabIndex        =   155
         Tag             =   "fracon"
         Top             =   3360
         Width           =   1200
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   2055
            TabIndex        =   147
            TabStop         =   0   'False
            Top             =   1020
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2055
            Style           =   1  'Graphical
            TabIndex        =   145
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   1
            Left            =   1350
            TabIndex        =   146
            Top             =   1020
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   1
            Left            =   2460
            TabIndex        =   179
            TabStop         =   0   'False
            Top             =   1020
            Width           =   2595
            _ExtentX        =   4577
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   0
            Left            =   1350
            TabIndex        =   144
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   0
            Left            =   2460
            TabIndex        =   180
            TabStop         =   0   'False
            Top             =   660
            Width           =   2595
            _ExtentX        =   4577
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   2
            Left            =   1350
            TabIndex        =   143
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   390
            TabIndex        =   183
            Top             =   300
            Width           =   915
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงรหัสเครื่องจักร"
            Height          =   195
            Index           =   1
            Left            =   90
            TabIndex        =   182
            Top             =   1020
            Width           =   1215
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักร"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   300
            TabIndex        =   181
            Top             =   660
            Width           =   1005
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0E0FF&
         Caption         =   "R201"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Index           =   1
         Left            =   6180
         TabIndex        =   148
         Tag             =   "fracon"
         Top             =   3210
         Width           =   1350
         Begin VB.CommandButton cmdDohNo 
            Caption         =   "..."
            Height          =   300
            Index           =   4
            Left            =   2955
            TabIndex        =   70
            TabStop         =   0   'False
            Top             =   2880
            Width           =   375
         End
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   9
            Left            =   2145
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   2490
            Width           =   375
         End
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   8
            Left            =   2145
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   2130
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   9
            Left            =   2145
            Style           =   1  'Graphical
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   1740
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   8
            Left            =   2145
            Style           =   1  'Graphical
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   1380
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   9
            Left            =   2580
            TabIndex        =   228
            TabStop         =   0   'False
            Top             =   1740
            Width           =   2580
            _ExtentX        =   4551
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   8
            Left            =   2580
            TabIndex        =   227
            TabStop         =   0   'False
            Top             =   1380
            Width           =   2580
            _ExtentX        =   4551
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   9
            Left            =   1650
            TabIndex        =   63
            Top             =   1740
            Width           =   435
            _ExtentX        =   767
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   8
            Left            =   1650
            TabIndex        =   61
            Top             =   1380
            Width           =   435
            _ExtentX        =   767
            _ExtentY        =   556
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   4785
            Style           =   1  'Graphical
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   300
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   2295
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   1020
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2295
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   2730
            TabIndex        =   158
            TabStop         =   0   'False
            Top             =   660
            Width           =   2430
            _ExtentX        =   4286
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
            Index           =   0
            Left            =   1650
            TabIndex        =   53
            Top             =   300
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
            Index           =   1
            Left            =   3660
            TabIndex        =   55
            Top             =   300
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   2730
            TabIndex        =   167
            TabStop         =   0   'False
            Top             =   1020
            Width           =   2430
            _ExtentX        =   4286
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   0
            Left            =   1650
            TabIndex        =   57
            Top             =   660
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   1
            Left            =   1650
            TabIndex        =   59
            Top             =   1020
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2775
            Style           =   1  'Graphical
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   300
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   9
            Left            =   2580
            TabIndex        =   382
            TabStop         =   0   'False
            Top             =   2490
            Width           =   2580
            _ExtentX        =   4551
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
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   8
            Left            =   2580
            TabIndex        =   383
            TabStop         =   0   'False
            Top             =   2130
            Width           =   2580
            _ExtentX        =   4551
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   9
            Left            =   1650
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   2490
            Width           =   435
            _ExtentX        =   767
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   8
            Left            =   1650
            TabIndex        =   65
            TabStop         =   0   'False
            Top             =   2130
            Width           =   435
            _ExtentX        =   767
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            Enabled         =   0   'False
            InputStyle      =   1
            MaxLength       =   2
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
         Begin MSMask.MaskEdBox mskDohNo 
            Height          =   300
            Index           =   4
            Left            =   1650
            TabIndex        =   69
            Top             =   2880
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtEqYYYY 
            Height          =   315
            Index           =   1
            Left            =   1650
            TabIndex        =   71
            Top             =   3240
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblDohNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            Height          =   195
            Index           =   4
            Left            =   30
            TabIndex        =   387
            Top             =   2910
            Width           =   1575
         End
         Begin VB.Label lblEqYYYY 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี ค.ศ. ที่ผลิต"
            Height          =   195
            Index           =   1
            Left            =   630
            TabIndex        =   386
            Top             =   3270
            Width           =   975
         End
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   9
            Left            =   1350
            TabIndex        =   385
            Top             =   2490
            Width           =   255
         End
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มเครื่องจักรกล"
            Height          =   255
            Index           =   8
            Left            =   390
            TabIndex        =   384
            Top             =   2130
            Width           =   1215
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   9
            Left            =   1425
            TabIndex        =   226
            Top             =   1770
            Width           =   180
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            Height          =   195
            Index           =   8
            Left            =   345
            TabIndex        =   225
            Top             =   1410
            Width           =   1260
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   1
            Left            =   1425
            TabIndex        =   166
            Top             =   1050
            Width           =   180
         End
         Begin VB.Label lblDate 
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   3435
            TabIndex        =   161
            Top             =   330
            Width           =   195
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ฯ ผู้บันทึก"
            Height          =   195
            Index           =   0
            Left            =   585
            TabIndex        =   160
            Top             =   690
            Width           =   1020
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   1290
            TabIndex        =   159
            Top             =   330
            Width           =   315
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00FFFFC0&
         Caption         =   "R205,R208"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   975
         Index           =   3
         Left            =   8970
         TabIndex        =   150
         Tag             =   "fracon"
         Top             =   2100
         Width           =   1185
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   1
            ItemData        =   "frmEMSS225.frx":0010
            Left            =   1530
            List            =   "frmEMSS225.frx":0017
            Style           =   2  'Dropdown List
            TabIndex        =   75
            Top             =   990
            Width           =   1425
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   0
            ItemData        =   "frmEMSS225.frx":0025
            Left            =   1530
            List            =   "frmEMSS225.frx":002C
            Style           =   2  'Dropdown List
            TabIndex        =   73
            Top             =   630
            Width           =   1425
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   7
            Left            =   2250
            TabIndex        =   80
            TabStop         =   0   'False
            Top             =   1710
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   6
            Left            =   2250
            TabIndex        =   78
            TabStop         =   0   'False
            Top             =   1350
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   1
            Left            =   1530
            TabIndex        =   72
            Top             =   270
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   6
            Left            =   2655
            TabIndex        =   193
            TabStop         =   0   'False
            Top             =   1350
            Width           =   2490
            _ExtentX        =   4392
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   7
            Left            =   2655
            TabIndex        =   194
            TabStop         =   0   'False
            Top             =   1710
            Width           =   2490
            _ExtentX        =   4392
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   6
            Left            =   1530
            TabIndex        =   77
            Top             =   1350
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   7
            Left            =   1530
            TabIndex        =   79
            Top             =   1710
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   14
            Left            =   3210
            TabIndex        =   74
            Top             =   630
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   15
            Left            =   3210
            TabIndex        =   76
            Top             =   990
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   1050
            TabIndex        =   201
            Top             =   990
            Width           =   435
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   1050
            TabIndex        =   200
            Top             =   630
            Width           =   435
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   1
            Left            =   570
            TabIndex        =   199
            Top             =   270
            Width           =   915
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   7
            Left            =   135
            TabIndex        =   198
            Top             =   1710
            Width           =   1350
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            Height          =   255
            Index           =   6
            Left            =   135
            TabIndex        =   197
            Top             =   1350
            Width           =   1350
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   15
            Left            =   2820
            TabIndex        =   196
            Top             =   990
            Width           =   345
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   14
            Left            =   2820
            TabIndex        =   195
            Top             =   630
            Width           =   345
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFC0&
         Caption         =   "R206,R207"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Index           =   4
         Left            =   7560
         TabIndex        =   151
         Tag             =   "fracon"
         Top             =   2160
         Width           =   1200
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   5
            Left            =   2250
            TabIndex        =   130
            TabStop         =   0   'False
            Top             =   2100
            Width           =   375
         End
         Begin VB.CommandButton cmdEqGroup 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Index           =   4
            Left            =   2250
            TabIndex        =   132
            TabStop         =   0   'False
            Top             =   2467
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   5
            Left            =   2250
            TabIndex        =   128
            TabStop         =   0   'False
            Top             =   1740
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   4
            Left            =   2250
            Style           =   1  'Graphical
            TabIndex        =   126
            TabStop         =   0   'False
            Top             =   1380
            Width           =   375
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   7
            ItemData        =   "frmEMSS225.frx":003A
            Left            =   1530
            List            =   "frmEMSS225.frx":003C
            Style           =   2  'Dropdown List
            TabIndex        =   123
            Top             =   1020
            Width           =   1425
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   6
            ItemData        =   "frmEMSS225.frx":003E
            Left            =   1530
            List            =   "frmEMSS225.frx":0040
            Style           =   2  'Dropdown List
            TabIndex        =   121
            Top             =   660
            Width           =   1425
         End
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   5
            Left            =   1530
            TabIndex        =   127
            Top             =   1740
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   5
            Left            =   2670
            TabIndex        =   184
            TabStop         =   0   'False
            Top             =   1740
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   4
            Left            =   1530
            TabIndex        =   125
            Top             =   1380
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   4
            Left            =   2670
            TabIndex        =   185
            TabStop         =   0   'False
            Top             =   1380
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   7
            Left            =   1530
            TabIndex        =   120
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   10
            Left            =   3330
            TabIndex        =   122
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   11
            Left            =   3330
            TabIndex        =   124
            Top             =   1020
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   4
            Left            =   2670
            TabIndex        =   336
            TabStop         =   0   'False
            Top             =   2460
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtEqGroupName 
            Height          =   315
            Index           =   5
            Left            =   2670
            TabIndex        =   337
            TabStop         =   0   'False
            Top             =   2100
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   4
            Left            =   1530
            TabIndex        =   131
            TabStop         =   0   'False
            Top             =   2460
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
         Begin EMS.SmartTextBox txtEqGroupCode 
            Height          =   315
            Index           =   5
            Left            =   1530
            TabIndex        =   129
            TabStop         =   0   'False
            Top             =   2100
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มเครื่องจักรกล"
            Height          =   195
            Index           =   5
            Left            =   270
            TabIndex        =   339
            Top             =   2130
            Width           =   1215
         End
         Begin VB.Label lblEqGroup 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   4
            Left            =   270
            TabIndex        =   338
            Top             =   2490
            Width           =   1215
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   5
            Left            =   270
            TabIndex        =   192
            Top             =   1770
            Width           =   1215
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   7
            Left            =   270
            TabIndex        =   191
            Top             =   330
            Width           =   1215
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   4
            Left            =   270
            TabIndex        =   190
            Top             =   1410
            Width           =   1215
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   7
            Left            =   270
            TabIndex        =   189
            Top             =   1050
            Width           =   1215
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   6
            Left            =   270
            TabIndex        =   188
            Top             =   690
            Width           =   1215
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   10
            Left            =   3060
            TabIndex        =   187
            Top             =   690
            Width           =   225
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   11
            Left            =   3060
            TabIndex        =   186
            Top             =   1050
            Width           =   225
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0E0FF&
         Caption         =   "R212,R213"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   1035
         Index           =   7
         Left            =   6180
         TabIndex        =   154
         Tag             =   "fracon"
         Top             =   2070
         Width           =   1320
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   2
            Left            =   1800
            TabIndex        =   87
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   3
            Left            =   1800
            TabIndex        =   89
            TabStop         =   0   'False
            Top             =   1020
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   4590
            Style           =   1  'Graphical
            TabIndex        =   85
            TabStop         =   0   'False
            Top             =   300
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   2220
            Style           =   1  'Graphical
            TabIndex        =   83
            TabStop         =   0   'False
            Top             =   300
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   1080
            TabIndex        =   82
            Top             =   300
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
            Index           =   3
            Left            =   3465
            TabIndex        =   84
            Top             =   300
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   2
            Left            =   2220
            TabIndex        =   168
            TabStop         =   0   'False
            Top             =   660
            Width           =   2745
            _ExtentX        =   4842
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   3
            Left            =   2220
            TabIndex        =   169
            TabStop         =   0   'False
            Top             =   1020
            Width           =   2745
            _ExtentX        =   4842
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   2
            Left            =   1080
            TabIndex        =   86
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   3
            Left            =   1080
            TabIndex        =   88
            Top             =   1020
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            Height          =   195
            Index           =   2
            Left            =   315
            TabIndex        =   171
            Top             =   660
            Width           =   720
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงหน่วยงาน"
            Height          =   195
            Index           =   3
            Left            =   180
            TabIndex        =   170
            Top             =   1020
            Width           =   855
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   660
            TabIndex        =   165
            Top             =   300
            Width           =   375
         End
         Begin VB.Label lblDate 
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   3165
            TabIndex        =   164
            Top             =   300
            Width           =   195
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00FFC0C0&
         Caption         =   "R203"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Index           =   2
         Left            =   10320
         TabIndex        =   149
         Tag             =   "fracon"
         Top             =   1080
         Width           =   1230
         Begin VB.CommandButton cmdDohNo 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   2895
            TabIndex        =   118
            TabStop         =   0   'False
            Top             =   2820
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   13
            Left            =   2370
            TabIndex        =   112
            TabStop         =   0   'False
            Top             =   1740
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   12
            Left            =   2370
            TabIndex        =   110
            TabStop         =   0   'False
            Top             =   1380
            Width           =   375
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   4
            ItemData        =   "frmEMSS225.frx":0042
            Left            =   1650
            List            =   "frmEMSS225.frx":0044
            Style           =   2  'Dropdown List
            TabIndex        =   105
            Top             =   660
            Width           =   1425
         End
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Index           =   10
            ItemData        =   "frmEMSS225.frx":0046
            Left            =   1650
            List            =   "frmEMSS225.frx":0048
            Style           =   2  'Dropdown List
            TabIndex        =   107
            Top             =   1020
            Width           =   1425
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   3
            Left            =   2370
            TabIndex        =   116
            TabStop         =   0   'False
            Top             =   2460
            Width           =   375
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Index           =   2
            Left            =   2370
            Style           =   1  'Graphical
            TabIndex        =   114
            TabStop         =   0   'False
            Top             =   2100
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   3
            Left            =   1650
            TabIndex        =   115
            Top             =   2460
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   3
            Left            =   2775
            TabIndex        =   211
            TabStop         =   0   'False
            Top             =   2460
            Width           =   2190
            _ExtentX        =   3863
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
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Index           =   2
            Left            =   1650
            TabIndex        =   113
            Top             =   2100
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Index           =   2
            Left            =   2775
            TabIndex        =   212
            TabStop         =   0   'False
            Top             =   2100
            Width           =   2190
            _ExtentX        =   3863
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   8
            Left            =   3330
            TabIndex        =   106
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   9
            Left            =   3330
            TabIndex        =   108
            Top             =   1020
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   12
            Left            =   2775
            TabIndex        =   311
            TabStop         =   0   'False
            Top             =   1380
            Width           =   2190
            _ExtentX        =   3863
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   12
            Left            =   1650
            TabIndex        =   109
            Top             =   1380
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   13
            Left            =   2775
            TabIndex        =   313
            TabStop         =   0   'False
            Top             =   1740
            Width           =   2190
            _ExtentX        =   3863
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   13
            Left            =   1650
            TabIndex        =   111
            Top             =   1740
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDohNo 
            Height          =   300
            Index           =   1
            Left            =   1650
            TabIndex        =   117
            Top             =   2820
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtEqYYYY 
            Height          =   315
            Index           =   0
            Left            =   1650
            TabIndex        =   119
            Top             =   3180
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Index           =   6
            Left            =   1650
            TabIndex        =   104
            Top             =   300
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   6
            Left            =   690
            TabIndex        =   381
            Top             =   330
            Width           =   915
         End
         Begin VB.Label lblEqYYYY 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี ค.ศ. ที่ผลิต"
            Height          =   195
            Index           =   0
            Left            =   630
            TabIndex        =   316
            Top             =   3210
            Width           =   975
         End
         Begin VB.Label lblDohNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            Height          =   195
            Index           =   1
            Left            =   30
            TabIndex        =   315
            Top             =   2850
            Width           =   1575
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   13
            Left            =   255
            TabIndex        =   314
            Top             =   1770
            Width           =   1350
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   12
            Left            =   255
            TabIndex        =   312
            Top             =   1410
            Width           =   1350
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   9
            Left            =   3060
            TabIndex        =   218
            Top             =   1050
            Width           =   225
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   8
            Left            =   2940
            TabIndex        =   217
            Top             =   690
            Width           =   345
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   4
            Left            =   1170
            TabIndex        =   216
            Top             =   690
            Width           =   435
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   10
            Left            =   1170
            TabIndex        =   215
            Top             =   1050
            Width           =   435
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   3
            Left            =   600
            TabIndex        =   214
            Top             =   2490
            Width           =   1005
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   360
            TabIndex        =   213
            Top             =   2130
            Width           =   1245
         End
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Height          =   1000
         Left            =   6180
         TabIndex        =   50
         Top             =   4320
         Width           =   1200
         Begin VB.OptionButton Option3 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เครื่องจักรในเงินทุน"
            Height          =   315
            Left            =   180
            TabIndex        =   51
            Top             =   240
            Value           =   -1  'True
            Visible         =   0   'False
            Width           =   1995
         End
         Begin VB.OptionButton Option4 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เครื่องจักรนอกเงินทุน"
            Height          =   315
            Left            =   180
            TabIndex        =   52
            Top             =   660
            Visible         =   0   'False
            Width           =   2115
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   855
         Left            =   6180
         TabIndex        =   162
         Top             =   120
         Width           =   5355
         Begin VB.Label lblReport 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00DD5500&
            Height          =   525
            Left            =   90
            TabIndex        =   163
            Top             =   240
            Width           =   5175
         End
      End
      Begin MSComctlLib.TreeView treeReport 
         Height          =   6195
         Left            =   60
         TabIndex        =   49
         Top             =   240
         Width           =   5985
         _ExtentX        =   10557
         _ExtentY        =   10927
         _Version        =   393217
         HideSelection   =   0   'False
         LabelEdit       =   1
         Style           =   7
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   525
      Left            =   7080
      TabIndex        =   396
      Top             =   5400
      Width           =   1245
   End
   Begin VB.Label lblEqType 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "รหัสเครื่องจักร"
      Height          =   195
      Index           =   12
      Left            =   0
      TabIndex        =   236
      Top             =   0
      Width           =   1005
   End
End
Attribute VB_Name = "frmEMSS225"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private rpt As clsReport
'Private cls As Object
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS225"
Private Const SCREEN_ID = "EMSS225"
Private Const TITLE_NAME = "รายงานเครื่องจักรกล"
Private mSCREEN_NO As String
Private mCurrent_Key_Report As String
Private mRenterType() As String

Private Const Check_True As String = 1
Private Const Check_False As String = 0

Private Const C201_DATE_FROM As Long = 0
Private Const C201_DATE_TO As Long = 1
Private Const C201_ORG_FROM As Long = 0
Private Const C201_ORG_TO As Long = 1
Private Const C201_EQ_TYPE_CODE_FROM As Long = 8
Private Const C201_EQ_TYPE_CODE_TO As Long = 9
Private Const C201_EQ_GROUP_CODE_FROM As Long = 8
Private Const C201_EQ_GROUP_CODE_TO As Long = 9
Private Const C201_DOH_NO As Long = 4
Private Const C201_EQ_YYYY As Long = 1

Private Const C202_YEAR As Long = 5
Private Const C202_ORG_FROM As Long = 10
Private Const C202_ORG_TO As Long = 11
Private Const C202_MONTH_FROM As Long = 2
Private Const C202_YEAR_FROM As Long = 12
Private Const C202_MONTH_TO As Long = 3
Private Const C202_YEAR_TO As Long = 13
Private Const C202_RENTER_TYPE As Long = 1

Private Const C203_YEAR As Long = 6
Private Const C203_ORG_FROM As Long = 12
Private Const C203_ORG_TO As Long = 13
Private Const C203_EQ_TYPE_CODE_FROM As Long = 2
Private Const C203_EQ_TYPE_CODE_TO As Long = 3
Private Const C203_MONTH_FROM As Long = 4
Private Const C203_YEAR_FROM As Long = 8
Private Const C203_MONTH_TO As Long = 10
Private Const C203_YEAR_TO As Long = 9
Private Const C203_DOH_NO As Long = 1
Private Const C203_EQ_YYYY As Long = 0

Private Const C204_YEAR As Long = 18
Private Const C204_EQ_TYPE_CODE_FROM As Long = 16
Private Const C204_EQ_TYPE_CODE_TO As Long = 15
Private Const C204_MONTH_FROM As Long = 8
Private Const C204_YEAR_FROM As Long = 19
Private Const C204_MONTH_TO As Long = 9
Private Const C204_YEAR_TO As Long = 21

Private Const C205_YEAR As Long = 1
Private Const C205_ORG_FROM As Long = 6
Private Const C205_ORG_TO As Long = 7
Private Const C205_MONTH_FROM As Long = 0
Private Const C205_YEAR_FROM As Long = 14
Private Const C205_MONTH_TO As Long = 1
Private Const C205_YEAR_TO As Long = 15

Private Const C206_YEAR As Long = 7
Private Const C206_EQ_TYPE_CODE_FROM As Long = 4
Private Const C206_EQ_TYPE_CODE_TO As Long = 5
Private Const C206_RENT_GROUP_CODE_FR As Long = 5
Private Const C206_RENT_GROUP_CODE_TO As Long = 4
Private Const C206_MONTH_FROM As Long = 6
Private Const C206_YEAR_FROM As Long = 10
Private Const C206_MONTH_TO As Long = 7
Private Const C206_YEAR_TO As Long = 11

Private Const C207_YEAR As Long = 7
Private Const C207_EQ_TYPE_CODE_FROM As Long = 4
Private Const C207_EQ_TYPE_CODE_TO As Long = 5
Private Const C207_RENT_GROUP_CODE_FR As Long = 5
Private Const C207_RENT_GROUP_CODE_TO As Long = 4
Private Const C207_MONTH_FROM As Long = 6
Private Const C207_YEAR_FROM As Long = 10
Private Const C207_MONTH_TO As Long = 7
Private Const C207_YEAR_TO As Long = 11

Private Const C208_YEAR As Long = 1
Private Const C208_ORG_FROM As Long = 6
Private Const C208_ORG_TO As Long = 7
Private Const C208_MONTH_FROM As Long = 0
Private Const C208_YEAR_FROM As Long = 14
Private Const C208_MONTH_TO As Long = 1
Private Const C208_YEAR_TO As Long = 15

Private Const C209_YEAR_FROM As Long = 0
Private Const C209_YEAR_TO As Long = 16
Private Const C209_ORG_FROM As Long = 4
Private Const C209_ORG_TO As Long = 5
Private Const C209_EQ_TYPE_CODE_FROM As Long = 10
Private Const C209_EQ_TYPE_CODE_TO As Long = 11
Private Const C209_EQ_GROUP_CODE_FROM As Long = 0
Private Const C209_EQ_GROUP_CODE_TO As Long = 1

Private Const C210_YEAR_FROM As Long = 4
Private Const C210_YEAR_TO As Long = 17
Private Const C210_EQ_TYPE_CODE_FROM As Long = 6
Private Const C210_EQ_TYPE_CODE_TO As Long = 7
Private Const C210_EQ_GROUP_CODE_FROM As Long = 2
Private Const C210_EQ_GROUP_CODE_TO As Long = 3

Private Const C211_ORG_CODE_FROM As Long = 51
Private Const C211_ORG_CODE_TO As Long = 52
Private Const C211_YEAR_MONTH_FR As Long = 51
Private Const C211_YEAR_MONTH_TO As Long = 52
Private Const C211_EQ_TYPE_CODE_FR As Long = 51
Private Const C211_EQ_TYPE_CODE_TO As Long = 52
Private Const C211_RENT_GROUP_CODE_FR As Long = 51
Private Const C211_RENT_GROUP_CODE_TO As Long = 52
Private Const C211_EQ_NUM_FR As Long = 1
Private Const C211_EQ_NUM_TO As Long = 2
Private Const C211_DOH_NO As Long = 0
Private Const C211_BUDGET_YEAR As Long = 51

Private Const C212_DATE_FROM As Long = 2
Private Const C212_DATE_TO As Long = 3
Private Const C212_ORG_FROM As Long = 2
Private Const C212_ORG_TO As Long = 3

Private Const C213_DATE_FROM As Long = 0
Private Const C213_DATE_TO As Long = 1
Private Const C213_ORG_FROM As Long = 0
Private Const C213_ORG_TO As Long = 1

Private Const C214_YEAR As Long = 3
Private Const C214_ORG_FROM As Long = 8
Private Const C214_ORG_TO As Long = 9
Private Const C214_EQ_TYPE_CODE_FROM = 17
Private Const C214_EQ_TYPE_CODE_TO = 18
Private Const C214_EQ_GROUP_CODE_FROM = 6
Private Const C214_EQ_GROUP_CODE_TO = 7
Private Const C214_EQ_NUM_FROM = 3
Private Const C214_EQ_NUM_TO = 4
Private Const C214_MONTH_FROM = 12
Private Const C214_MONTH_TO = 13
Private Const C214_DOH_NO = 2
Private Const C214_OPTION_ORG = 0
Private Const C214_OPTION_RENTER = 1
Private Const C214_RENTER_TYPE = 0
Private Const C214_RENTER_NAME = 0

Private Const C215_BUDGET_EQUIP_TYPE As Long = 3
Private Const C215_BUDGET_YEAR As Long = 52
Private Const C215_ORG_CODE_FR As Long = 53
Private Const C215_ORG_CODE_TO As Long = 54
Private Const C215_MONTH_FR As Long = 53
Private Const C215_MONTH_TO As Long = 54
Private Const C215_YEAR_FR As Long = 53
Private Const C215_YEAR_TO As Long = 54
Private Const C215_ORDER_BY_ORG = 0
Private Const C215_ORDER_BY_RENTER = 1
Private Const C215_RENTER_TYPE = 51
Private Const C215_RENTER_NAME = 51

Private Const C217_CON_DATE_FROM As Long = 5
Private Const C217_CON_DATE_TO As Long = 6
Private Const C217_RENT_ORG_FROM As Long = 14
Private Const C217_RENT_ORG_TO As Long = 15
Private Const C217_DOH_ID As Long = 3

Private Const C218_SEND_DATE_FR As Integer = 4
Private Const C218_SEND_DATE_TO As Integer = 7
Private Const C218_RENT_ORG_ID As Long = 16

Private Const CONST_SERVICE_OPTION_1_1 = 1
Private Const CONST_SERVICE_OPTION_1_2 = 2

Dim flagPrint As Boolean
Dim FlagSelectRpt As Boolean

Private Function ProcessReport() As Boolean
On Error GoTo ErrHandle
Dim pSuccess As Boolean
Dim cls As Object
Dim pVSP As SVSP
Dim inDot As Long
Dim tmpData As String
Dim frm As frmEMSS299

Dim pTmp1 As String
Dim pSSS As String
         
   ProcessReport = False
   Load frmPreview
   
   Set frm = New frmEMSS299
   
   Dim pFormatMachine As String
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      pFormatMachine = gConstMachineFormat9
   Else
      pFormatMachine = gConstMachineFormat8
   End If
   
   Select Case mCurrent_Key_Report
      Case "EMSR201"

         Set cls = New clsRptEMSR201
         Set pVSP = frmPreview.mSVSP
         cls.LET_VSP = pVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.BUDGET_YEAR = val(GetBudgetYear(mskDate(C201_DATE_FROM).Text))
         cls.DOC_DATE_FROM = DateDMY2YMD(mskDate(C201_DATE_FROM).Text)
         If mskDate(C201_DATE_TO).Text <> gConstMskDate Then
            cls.DOC_DATE_TO = DateDMY2YMD(mskDate(C201_DATE_TO).Text)
         Else
            cls.DOC_DATE_TO = ""
         End If
         If mskOrgCode(C201_ORG_FROM).Text <> "___-__" And Len(txtOrgName(C201_ORG_FROM).Text) > 0 Then
            cls.ORG_CODE_FROM = Left$(mskOrgCode(C201_ORG_FROM).Text, 3) & Right$(mskOrgCode(C201_ORG_FROM).Text, 2)
         End If
         If mskOrgCode(C201_ORG_TO).Text <> "___-__" And Len(txtOrgName(C201_ORG_TO).Text) > 0 Then
            cls.ORG_CODE_TO = Left$(mskOrgCode(C201_ORG_TO).Text, 3) & Right$(mskOrgCode(C201_ORG_TO).Text, 2)
         End If
         If mskOrgCode(C201_ORG_FROM).Text > mskOrgCode(C201_ORG_TO).Text Then
            Call MsgBox(GetMsg(Invalid_Data, lblOrg(C201_ORG_FROM).Caption, lblOrg(C201_ORG_FROM).Caption & "ต้องไม่มากกว่า" & lblOrg(C201_ORG_TO).Caption))
            mskOrgCode(C201_ORG_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Len(txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).Text) > 0 Then
            If Len(txtEqTypeName(C201_EQ_TYPE_CODE_FROM).Text) = 0 Then
               If Not GetEquipType(C201_EQ_TYPE_CODE_FROM) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_FROM = txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).Text
         End If
         If Len(txtEqTypeCode(C201_EQ_TYPE_CODE_TO).Text) > 0 Then
            If Len(txtEqTypeName(C201_EQ_TYPE_CODE_TO).Text) = 0 Then
               If Not GetEquipType(C201_EQ_TYPE_CODE_TO) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            If txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).Text > txtEqTypeCode(C201_EQ_TYPE_CODE_TO).Text Then
               Call MsgBox(GetMsg(Invalid_Data, lblEqType(C201_EQ_TYPE_CODE_FROM).Caption, lblEqType(C201_EQ_TYPE_CODE_FROM).Caption & "ต้องไม่มากกว่า" & lblEqType(C201_EQ_TYPE_CODE_TO).Caption))
               txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
             '/* kam add 1/6/2547
            ElseIf txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).Text = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblEqType(C201_EQ_TYPE_CODE_FROM).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
            '*/
            End If
            cls.EQ_TYPE_CODE_TO = txtEqTypeCode(C201_EQ_TYPE_CODE_TO).Text
         End If
         
         cls.EQ_TYPE_NAME_FROM = txtEqTypeName(C201_EQ_TYPE_CODE_FROM).Text
         cls.EQ_TYPE_NAME_TO = txtEqTypeName(C201_EQ_TYPE_CODE_TO).Text
         
         cls.EQ_GROUP_NAME_FROM = txtEqGroupName(C201_EQ_GROUP_CODE_FROM).Text
         cls.EQ_GROUP_NAME_TO = txtEqGroupName(C201_EQ_GROUP_CODE_TO).Text
         
         cls.EQ_GROUP_CODE_FROM = txtEqGroupCode(C201_EQ_GROUP_CODE_FROM).Text
         cls.EQ_GROUP_CODE_TO = txtEqGroupCode(C201_EQ_GROUP_CODE_TO).Text
         cls.EQ_YYYY = txtEqYYYY(C201_EQ_YYYY).Text
         If mskDohNo(C201_DOH_NO).Text <> ClearMskEd(mskDohNo(C201_DOH_NO)) Then
            cls.DOH_NO = Replace(mskDohNo(C201_DOH_NO).Text, "-", "")
         Else
            cls.DOH_NO = ""
         End If
         
      Case "EMSR202"
'         Call validate_data_preview

         Set cls = New clsRptEMSR202

         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
'            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
            cls.LET_REPORT_NAME = "รายงานสรุปยอดค่าเช่าเครื่องจักรกล"
         End If
         cls.LET_VSP = pVSP
         cls.BUDGET_YEAR = txtYear(C202_YEAR).Text
         
         If mskOrgCode(C202_ORG_FROM).Text <> "___-__" And Len(txtOrgName(C202_ORG_FROM).Text) > 0 Then
            cls.ORG_ID = mskOrgCode(C202_ORG_FROM).tag
         End If
         
         If cboMonth(C202_MONTH_FROM).listindex < 1 And cboMonth(C202_MONTH_TO).listindex < 1 Then
            cls.MONTH_FROM = 10
            cls.YEAR_FROM = val(txtYear(C202_YEAR).Text) - 1
            cls.MONTH_TO = 9
            cls.YEAR_TO = val(txtYear(C202_YEAR).Text)
         Else
            If cboMonth(C202_MONTH_FROM).listindex < 4 Then
               cls.MONTH_FROM = cboMonth(C202_MONTH_FROM).listindex + 9
            Else
               cls.MONTH_FROM = "0" & (cboMonth(C202_MONTH_FROM).listindex - 3)
            End If
            cls.YEAR_FROM = val(txtYear(C202_YEAR_FROM).Text)
            If cboMonth(C202_MONTH_TO).listindex < 4 Then
               cls.MONTH_TO = cboMonth(C202_MONTH_TO).listindex + 9
            Else
               cls.MONTH_TO = "0" & (cboMonth(C202_MONTH_TO).listindex - 3)
            End If
            cls.YEAR_TO = val(txtYear(C202_YEAR_TO).Text)
         End If
         If optOrg.value Then
            cls.SERVICE_OPTION = "1"
         ElseIf optRenter.value Then
            cls.SERVICE_OPTION = "2"
            cls.RENTER_TYPE = GetRenterTypeCode(cboRenterType(1))
            cls.RENTER_NAME = Trim$(txtName.Text)
         End If
         
         cls.ORG_CODE_FROM = Format_Org(mskOrgCode(C202_ORG_FROM).Text, False)
         cls.ORG_CODE_TO = Format_Org(mskOrgCode(C202_ORG_TO).Text, False)
         
         If cboDataTypeR202.listindex = 0 Then
            cls.DATA_TYPE = "R"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่า"
         ElseIf cboDataTypeR202.listindex = 1 Then
            cls.DATA_TYPE = "M"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการใช้"
         Else
            cls.DATA_TYPE = "A"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่าและใช้"
         End If
         
      Case "EMSR203"
'         Call validate_data_preview

         Set cls = New clsRptEMSR203
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         cls.BUDGET_YEAR = txtYear(C203_YEAR).Text
         
         If mskOrgCode(C203_ORG_FROM).Text <> "___-__" And Len(txtOrgName(C203_ORG_FROM).Text) > 0 Then
            cls.ORG_CODE_FROM = Replace(mskOrgCode(C203_ORG_FROM).Text, "-", "")
         End If
         If mskOrgCode(C203_ORG_TO).Text <> "___-__" And Len(txtOrgName(C203_ORG_TO).Text) > 0 Then
            cls.ORG_CODE_TO = Replace(mskOrgCode(C203_ORG_TO).Text, "-", "")
         End If
         
         If Len(txtEqTypeCode(C203_EQ_TYPE_CODE_FROM).Text) > 0 Then
            If Len(txtEqTypeName(C203_EQ_TYPE_CODE_FROM).Text) = 0 Then
               If Not GetEquipType(C203_EQ_TYPE_CODE_FROM) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_FROM = txtEqTypeCode(C203_EQ_TYPE_CODE_FROM).Text
         End If
         If Len(txtEqTypeCode(C203_EQ_TYPE_CODE_TO).Text) > 0 Then
            If Len(txtEqTypeName(C203_EQ_TYPE_CODE_TO).Text) = 0 Then
               If Not GetEquipType(C203_EQ_TYPE_CODE_TO) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            If txtEqTypeCode(C203_EQ_TYPE_CODE_FROM).Text > txtEqTypeCode(C203_EQ_TYPE_CODE_TO).Text Then
               Call MsgBox(GetMsg(Invalid_Data, lblEqType(C203_EQ_TYPE_CODE_FROM).Caption, lblEqType(C203_EQ_TYPE_CODE_FROM).Caption & "ต้องไม่มากกว่า" & lblEqType(C203_EQ_TYPE_CODE_TO).Caption))
               txtEqTypeCode(C203_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
             '/* kam add 1/6/2547
            ElseIf txtEqTypeCode(C203_EQ_TYPE_CODE_FROM).Text = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblEqType(C203_EQ_TYPE_CODE_FROM).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtEqTypeCode(C203_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
            '*/
            End If
            cls.EQ_TYPE_CODE_TO = txtEqTypeCode(C203_EQ_TYPE_CODE_TO).Text
         End If
         If cboMonth(C203_MONTH_FROM).listindex < 1 And cboMonth(C203_MONTH_TO).listindex < 1 Then
            cls.MONTH_FROM = 10
            cls.YEAR_FROM = val(txtYear(C203_YEAR).Text) - 1
            cls.MONTH_TO = 9
            cls.YEAR_TO = val(txtYear(C203_YEAR).Text)
         Else
            If cboMonth(C203_MONTH_FROM).listindex < 4 Then
               cls.MONTH_FROM = cboMonth(C203_MONTH_FROM).listindex + 9
            Else
               cls.MONTH_FROM = "0" & cboMonth(C203_MONTH_FROM).listindex - 3
            End If
            If cboMonth(C203_MONTH_TO).listindex < 4 Then
               cls.MONTH_TO = cboMonth(C203_MONTH_TO).listindex + 9
            Else
               cls.MONTH_TO = "0" & cboMonth(C203_MONTH_TO).listindex - 3
            End If
            cls.YEAR_FROM = val(txtYear(C203_YEAR_FROM).Text)
            cls.YEAR_TO = val(txtYear(C203_YEAR_TO).Text)
         End If
         
         If Trim$(mskDohNo(C203_DOH_NO).Text) <> ClearMskEd(mskDohNo(C203_DOH_NO)) Then
            cls.DOH_NO = Replace(Trim$(mskDohNo(C203_DOH_NO).Text), "-", "")
         End If
      
         If Trim$(txtEqYYYY(C203_EQ_YYYY).Text) <> "" Then
            cls.EQ_YYYY = Trim$(txtEqYYYY(C203_EQ_YYYY).Text)
         End If

      Case "EMSR204"
'         Call validate_data_preview

         Set cls = New clsRptEMSR204
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         cls.BUDGET_YEAR = txtYear(C204_YEAR).Text
         If txtEqTypeCode(C204_EQ_TYPE_CODE_FROM).Text <> "" Then
            If Len(txtEqTypeName(C204_EQ_TYPE_CODE_FROM).Text) = 0 Then
               If Not GetEquipType(C204_EQ_TYPE_CODE_FROM) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_FROM = txtEqTypeCode(C204_EQ_TYPE_CODE_FROM).Text
         End If
         If txtEqTypeCode(C204_EQ_TYPE_CODE_TO).Text <> "" Then
            If Len(txtEqTypeName(C204_EQ_TYPE_CODE_TO).Text) = 0 Then
               If Not GetEquipType(C204_EQ_TYPE_CODE_TO) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            If txtEqTypeCode(C204_EQ_TYPE_CODE_FROM).Text > txtEqTypeCode(C204_EQ_TYPE_CODE_TO).Text Then
               Call MsgBox(GetMsg(Invalid_Data, lblEqType(C204_EQ_TYPE_CODE_FROM).Caption, lblEqType(C204_EQ_TYPE_CODE_FROM).Caption & "ต้องไม่มากกว่า" & lblEqType(C204_EQ_TYPE_CODE_TO).Caption))
               txtEqTypeCode(C204_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
            '/* kam add 1/6/2547
            ElseIf txtEqTypeCode(C204_EQ_TYPE_CODE_FROM).Text = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblEqType(C204_EQ_TYPE_CODE_FROM).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtEqTypeCode(C204_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
            '*/
            End If
            cls.EQ_TYPE_CODE_TO = txtEqTypeCode(C204_EQ_TYPE_CODE_TO).Text
         End If
         If cboMonth(C204_MONTH_FROM).listindex < 1 And cboMonth(C204_MONTH_TO).listindex < 1 Then
            cls.MONTH_FROM = 10
            cls.YEAR_FROM = val(txtYear(C204_YEAR).Text) - 1
            cls.MONTH_TO = 9
            cls.YEAR_TO = val(txtYear(C204_YEAR).Text)
         Else
            If cboMonth(C204_MONTH_FROM).listindex < 4 Then
               cls.MONTH_FROM = cboMonth(C204_MONTH_FROM).listindex + 9
            Else
               cls.MONTH_FROM = "0" & cboMonth(C204_MONTH_FROM).listindex - 3
            End If
            If cboMonth(C204_MONTH_TO).listindex < 4 Then
               cls.MONTH_TO = cboMonth(C204_MONTH_TO).listindex + 9
            Else
               cls.MONTH_TO = "0" & cboMonth(C204_MONTH_TO).listindex - 3
            End If
'            cls.MONTH_FROM = cboMonth(C204_MONTH_FROM).listindex
            cls.YEAR_FROM = val(txtYear(C204_YEAR_FROM).Text)
'            cls.MONTH_TO = cboMonth(C204_MONTH_TO).listindex
            cls.YEAR_TO = val(txtYear(C204_YEAR_TO).Text)
         End If
         
      Case "EMSR205"
'      Call validate_data_preview

         Set cls = New clsRptEMSR205
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         cls.BUDGET_YEAR = txtYear(C205_YEAR).Text
         If mskOrgCode(C205_ORG_FROM).Text <> "___-__" And Len(txtOrgName(C205_ORG_FROM).Text) > 0 Then
            cls.ORG_CODE_FROM = Left$(mskOrgCode(C205_ORG_FROM).Text, 3) & Right$(mskOrgCode(C205_ORG_FROM).Text, 2)
         End If
         If mskOrgCode(C205_ORG_TO).Text <> "___-__" And Len(txtOrgName(C205_ORG_TO).Text) > 0 Then
            cls.ORG_CODE_TO = Left$(mskOrgCode(C205_ORG_TO).Text, 3) & Right$(mskOrgCode(C205_ORG_TO).Text, 2)
         End If
         If mskOrgCode(C205_ORG_TO).Text <> "___-__" Then
            If mskOrgCode(C205_ORG_FROM).Text > mskOrgCode(C205_ORG_TO).Text Then
               Call MsgBox(GetMsg(Invalid_Data, lblOrg(C205_ORG_FROM).Caption, lblOrg(C205_ORG_FROM).Caption & "ต้องไม่มากกว่า" & lblOrg(C205_ORG_TO).Caption))
               mskOrgCode(C205_ORG_FROM).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If cboMonth(C205_MONTH_FROM).listindex < 1 And cboMonth(C205_MONTH_TO).listindex < 1 Then
            cls.MONTH_FROM = 10
            cls.YEAR_FROM = val(txtYear(C205_YEAR).Text) - 1
            cls.MONTH_TO = 9
            cls.YEAR_TO = val(txtYear(C205_YEAR).Text)
         Else
            If cboMonth(C205_MONTH_FROM).listindex < 4 Then
               cls.MONTH_FROM = cboMonth(C205_MONTH_FROM).listindex + 9
            Else
               cls.MONTH_FROM = "0" & cboMonth(C205_MONTH_FROM).listindex - 3
            End If
            If cboMonth(C205_MONTH_TO).listindex < 4 Then
               cls.MONTH_TO = cboMonth(C205_MONTH_TO).listindex + 9
            Else
               cls.MONTH_TO = "0" & cboMonth(C205_MONTH_TO).listindex - 3
            End If
'            cls.MONTH_FROM = cboMonth(C205_MONTH_FROM).listindex
            cls.YEAR_FROM = val(txtYear(C205_YEAR_FROM).Text)
'            cls.MONTH_TO = cboMonth(C205_MONTH_TO).listindex
            cls.YEAR_TO = val(txtYear(C205_YEAR_TO).Text)
         End If
         
      Case "EMSR206"
'      Call validate_data_preview

         Set cls = New clsRptEMSR206
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         cls.BUDGET_YEAR = txtYear(C206_YEAR).Text
         If Len(txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).Text) > 0 Then
            If Len(txtEqTypeName(C206_EQ_TYPE_CODE_FROM).Text) = 0 Then
               If Not GetEquipType(C206_EQ_TYPE_CODE_FROM) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_FROM = txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).Text
         End If
         If Len(txtEqTypeCode(C206_EQ_TYPE_CODE_TO).Text) > 0 Then
            If Len(txtEqTypeName(C206_EQ_TYPE_CODE_TO).Text) = 0 Then
               If Not GetEquipType(C206_EQ_TYPE_CODE_TO) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            If txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).Text > txtEqTypeCode(C206_EQ_TYPE_CODE_TO).Text Then
               Call MsgBox(GetMsg(Invalid_Data, lblEqType(C206_EQ_TYPE_CODE_FROM).Caption, lblEqType(C206_EQ_TYPE_CODE_FROM).Caption & "ต้องไม่มากกว่า" & lblEqType(C206_EQ_TYPE_CODE_TO).Caption))
               txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
            '/* kam add 1/6/2547
            ElseIf txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).Text = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblEqType(C206_EQ_TYPE_CODE_FROM).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
            '*/
            End If

            cls.EQ_TYPE_CODE_TO = txtEqTypeCode(C206_EQ_TYPE_CODE_TO).Text
         End If
         
         If Trim$(txtEqGroupCode(C206_RENT_GROUP_CODE_FR).Text) <> "" Then
            cls.RENT_GROUP_CODE_FR = Trim$(txtEqGroupCode(C206_RENT_GROUP_CODE_FR).Text)
         End If
         If Trim$(txtEqGroupCode(C206_RENT_GROUP_CODE_TO).Text) <> "" Then
            cls.RENT_GROUP_CODE_TO = Trim$(txtEqGroupCode(C206_RENT_GROUP_CODE_TO).Text)
         End If
         
         If cboMonth(C206_MONTH_FROM).listindex < 1 And cboMonth(C206_MONTH_TO).listindex < 1 Then
            cls.MONTH_FROM = 10
            cls.YEAR_FROM = val(txtYear(C206_YEAR).Text) - 1
            cls.MONTH_TO = 9
            cls.YEAR_TO = val(txtYear(C206_YEAR).Text)
         Else
            
            Call GetIndexOfCboBudgetMonth(cboMonth(C206_MONTH_FROM), tmpData)
            cls.MONTH_FROM = tmpData
            cls.YEAR_FROM = val(txtYear(C206_YEAR_FROM).Text)
            
            
            Call GetIndexOfCboBudgetMonth(cboMonth(C206_MONTH_TO), tmpData)
            cls.MONTH_TO = tmpData
            cls.YEAR_TO = val(txtYear(C206_YEAR_TO).Text)
            
'            cls.MONTH_FROM = cboMonth(C206_MONTH_FROM).listindex
            
'            cls.MONTH_TO = cboMonth(C206_MONTH_TO).listindex
            
         End If

      Case "EMSR207"
     
         Set cls = New clsRptEMSR207
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         cls.BUDGET_YEAR = txtYear(C207_YEAR).Text
         If Len(txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).Text) > 0 Then
            If Len(txtEqTypeName(C207_EQ_TYPE_CODE_FROM).Text) = 0 Then
               If Not GetEquipType(C207_EQ_TYPE_CODE_FROM) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_FROM = txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).Text
         End If
         If Len(txtEqTypeCode(C207_EQ_TYPE_CODE_TO).Text) > 0 Then
            If Len(txtEqTypeName(C207_EQ_TYPE_CODE_TO).Text) = 0 Then
               If Not GetEquipType(C207_EQ_TYPE_CODE_TO) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            If txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).Text > txtEqTypeCode(C207_EQ_TYPE_CODE_TO).Text Then
               Call MsgBox(GetMsg(Invalid_Data, lblEqType(C207_EQ_TYPE_CODE_FROM).Caption, lblEqType(C207_EQ_TYPE_CODE_FROM).Caption & "ต้องไม่มากกว่า" & lblEqType(C207_EQ_TYPE_CODE_TO).Caption))
               txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
            '/* kam add 1/6/2547
            ElseIf txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).Text = "" Then
               Call MsgBox(GetMsg(Missing_Data, lblEqType(C207_EQ_TYPE_CODE_FROM).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).SetFocus
               GoTo BEFORE_EXIT
            '*/
            End If

            cls.EQ_TYPE_CODE_TO = txtEqTypeCode(C207_EQ_TYPE_CODE_TO).Text
         End If
         If cboMonth(C207_MONTH_FROM).listindex < 1 And cboMonth(C207_MONTH_TO).listindex < 1 Then
            cls.MONTH_FROM = 10
            cls.YEAR_FROM = val(txtYear(C207_YEAR).Text) - 1
            cls.MONTH_TO = 9
            cls.YEAR_TO = val(txtYear(C207_YEAR).Text)
         Else
            If cboMonth(C207_MONTH_FROM).listindex < 4 Then
               cls.MONTH_FROM = cboMonth(C207_MONTH_FROM).listindex + 9
            Else
               cls.MONTH_FROM = "0" & cboMonth(C207_MONTH_FROM).listindex - 3
            End If
            If cboMonth(C207_MONTH_TO).listindex < 4 Then
               cls.MONTH_TO = cboMonth(C207_MONTH_TO).listindex + 9
            Else
               cls.MONTH_TO = "0" & cboMonth(C207_MONTH_TO).listindex - 3
            End If
'            cls.MONTH_FROM = cboMonth(C207_MONTH_FROM).listindex
            cls.YEAR_FROM = val(txtYear(C207_YEAR_FROM).Text)
'            cls.MONTH_TO = cboMonth(C207_MONTH_TO).listindex
            cls.YEAR_TO = val(txtYear(C207_YEAR_TO).Text)
         End If
'         If Len(Trim$(txtRentType.Text)) > 0 Then
'            cls.RENT_TYPE = txtRentType.Text
'         End If

      Case "EMSR208"
'         Call validate_data_preview

         Set cls = New clsRptEMSR208
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         cls.BUDGET_YEAR = txtYear(C208_YEAR).Text
         If mskOrgCode(C208_ORG_FROM).Text <> "___-__" And Len(txtOrgName(C208_ORG_FROM).Text) > 0 Then
            cls.ORG_CODE_FROM = Left$(mskOrgCode(C208_ORG_FROM).Text, 3) & Right$(mskOrgCode(C208_ORG_FROM).Text, 2)
         End If
         If mskOrgCode(C208_ORG_TO).Text <> "___-__" And Len(txtOrgName(C208_ORG_TO).Text) > 0 Then
            cls.ORG_CODE_TO = Left$(mskOrgCode(C208_ORG_TO).Text, 3) & Right$(mskOrgCode(C208_ORG_TO).Text, 2)
         End If
         If mskOrgCode(C208_ORG_TO).Text <> "___-__" Then
            If mskOrgCode(C208_ORG_FROM).Text > mskOrgCode(C208_ORG_TO).Text Then
               Call MsgBox(GetMsg(Invalid_Data, lblOrg(C208_ORG_FROM).Caption, lblOrg(C208_ORG_FROM).Caption & "ต้องไม่มากกว่า" & lblOrg(C208_ORG_TO).Caption))
               mskOrgCode(C208_ORG_FROM).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If cboMonth(C208_MONTH_FROM).listindex < 1 And cboMonth(C208_MONTH_TO).listindex < 1 Then
            cls.MONTH_FROM = 10
            cls.YEAR_FROM = val(txtYear(C208_YEAR).Text) - 1
            cls.MONTH_TO = 9
            cls.YEAR_TO = val(txtYear(C208_YEAR).Text)
         Else
            If cboMonth(C208_MONTH_FROM).listindex < 4 Then
               cls.MONTH_FROM = cboMonth(C208_MONTH_FROM).listindex + 9
            Else
               cls.MONTH_FROM = "0" & cboMonth(C208_MONTH_FROM).listindex - 3
            End If
            If cboMonth(C208_MONTH_TO).listindex < 4 Then
               cls.MONTH_TO = cboMonth(C208_MONTH_TO).listindex + 9
            Else
               cls.MONTH_TO = "0" & cboMonth(C208_MONTH_TO).listindex - 3
            End If
'            cls.MONTH_FROM = cboMonth(C208_MONTH_FROM).listindex
            cls.YEAR_FROM = val(txtYear(C208_YEAR_FROM).Text)
'            cls.MONTH_TO = cboMonth(C208_MONTH_TO).listindex
            cls.YEAR_TO = val(txtYear(C208_YEAR_TO).Text)
         End If
      Case "EMSR209"
         'Call validate_data_preview
         Set cls = New clsRptEMSR209_210
         Set pVSP = frmPreview.mSVSP
         
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         
         cls.LET_VSP = pVSP
         cls.REPORT_CODE = mCurrent_Key_Report
         cls.YEAR_FROM = txtYear(C209_YEAR_FROM).Text
         If Len(txtYear(C209_YEAR_TO).Text) > 0 Then
            cls.YEAR_TO = txtYear(C209_YEAR_TO).Text
         Else
            cls.YEAR_TO = txtYear(C209_YEAR_FROM).Text
         End If
         If mskOrgCode(C209_ORG_FROM).Text <> "___-__" And Len(txtOrgName(C209_ORG_FROM).Text) > 0 Then
            cls.ORG_CODE_FROM = Left$(mskOrgCode(C209_ORG_FROM).Text, 3) & Right$(mskOrgCode(C209_ORG_FROM).Text, 2)
         End If
         If mskOrgCode(C209_ORG_TO).Text <> "___-__" And Len(txtOrgName(C209_ORG_TO).Text) > 0 Then
            cls.ORG_CODE_TO = Left$(mskOrgCode(C209_ORG_TO).Text, 3) & Right$(mskOrgCode(C209_ORG_TO).Text, 2)
         End If
         If mskOrgCode(C209_ORG_TO).Text <> "___-__" Then
            If mskOrgCode(C209_ORG_FROM).Text > mskOrgCode(C209_ORG_TO).Text Then
               Call MsgBox(GetMsg(Invalid_Data, lblOrg(C209_ORG_FROM).Caption, lblOrg(C209_ORG_FROM).Caption & "ต้องไม่มากกว่า" & lblOrg(C209_ORG_TO).Caption))
               mskOrgCode(C209_ORG_FROM).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
        
         If Len(txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).Text) > 0 Then
            If Len(txtEqTypeName(C209_EQ_TYPE_CODE_FROM).Text) = 0 Then
               If Not GetEquipType(C209_EQ_TYPE_CODE_FROM) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_FROM = txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).Text
         End If
         If Len(txtEqTypeCode(C209_EQ_TYPE_CODE_TO).Text) > 0 Then
            If Len(txtEqTypeName(C209_EQ_TYPE_CODE_TO).Text) = 0 Then
               If Not GetEquipType(C209_EQ_TYPE_CODE_TO) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_TO = txtEqTypeCode(C209_EQ_TYPE_CODE_TO).Text
         End If
                
         If Len(txtEqGroupCode(C209_EQ_GROUP_CODE_FROM).Text) > 0 Then
            If Len(txtEqGroupName(C209_EQ_GROUP_CODE_FROM).Text) = 0 Then
               If Not GetEqRentGroup(C209_EQ_GROUP_CODE_FROM, txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).Text) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_RENT_GROUP_CODE_FROM = txtEqGroupCode(C209_EQ_GROUP_CODE_FROM).Text
         End If
         If Len(txtEqGroupCode(C209_EQ_GROUP_CODE_TO).Text) > 0 Then
            If Len(txtEqGroupName(C209_EQ_GROUP_CODE_TO).Text) = 0 Then
               If Not GetEqRentGroup(C209_EQ_GROUP_CODE_TO, txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).Text) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_RENT_GROUP_CODE_TO = txtEqGroupCode(C209_EQ_GROUP_CODE_TO).Text
         End If
         
      Case "EMSR210"
         'Call validate_data_preview
         Set cls = New clsRptEMSR209_210
         Set pVSP = frmPreview.mSVSP
         
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         
         cls.LET_VSP = pVSP
         cls.REPORT_CODE = mCurrent_Key_Report
         cls.YEAR_FROM = txtYear(C210_YEAR_FROM).Text
         If Len(txtYear(C210_YEAR_TO).Text) > 0 Then
            cls.YEAR_TO = txtYear(C210_YEAR_TO).Text
         Else
            cls.YEAR_TO = txtYear(C210_YEAR_FROM).Text
         End If
         
         If Len(txtEqTypeCode(C210_EQ_TYPE_CODE_FROM).Text) > 0 Then
            If Len(txtEqTypeName(C210_EQ_TYPE_CODE_FROM).Text) = 0 Then
               If Not GetEquipType(C210_EQ_TYPE_CODE_FROM) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_FROM = txtEqTypeCode(C210_EQ_TYPE_CODE_FROM).Text
         End If
         If Len(txtEqTypeCode(C210_EQ_TYPE_CODE_TO).Text) > 0 Then
            If Len(txtEqTypeName(C210_EQ_TYPE_CODE_TO).Text) = 0 Then
               If Not GetEquipType(C210_EQ_TYPE_CODE_TO) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_TO = txtEqTypeCode(C210_EQ_TYPE_CODE_TO).Text
         End If
                
         If Len(txtEqGroupCode(C210_EQ_GROUP_CODE_FROM).Text) > 0 Then
            If Len(txtEqGroupName(C210_EQ_GROUP_CODE_FROM).Text) = 0 Then
               If Not GetEqRentGroup(C210_EQ_GROUP_CODE_FROM, txtEqTypeCode(C210_EQ_TYPE_CODE_FROM).Text) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_RENT_GROUP_CODE_FROM = txtEqGroupCode(C210_EQ_GROUP_CODE_FROM).Text
         End If
         If Len(txtEqGroupCode(C210_EQ_GROUP_CODE_TO).Text) > 0 Then
            If Len(txtEqGroupName(C210_EQ_GROUP_CODE_TO).Text) = 0 Then
               If Not GetEqRentGroup(C210_EQ_GROUP_CODE_TO, txtEqTypeCode(C210_EQ_TYPE_CODE_FROM).Text) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_RENT_GROUP_CODE_TO = txtEqGroupCode(C210_EQ_GROUP_CODE_TO).Text
         End If
                  
      Case "EMSR211"  '(ใช้ เหมือนกัน EMSR214)
'         Call validate_data_preview

         Set cls = New clsRptEMSR211
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP

         cls.BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
         cls.BUDGET_YEAR = Trim$(txtYear(C211_BUDGET_YEAR).Text)
         If Trim$(mskOrgCode(C211_ORG_CODE_FROM).Text) <> "" Then
            cls.ORG_CODE_FROM = Trim$(mskOrgCode(C211_ORG_CODE_FROM).Text)
         End If
         If Trim$(mskOrgCode(C211_ORG_CODE_TO).Text) <> "" Then
            cls.ORG_CODE_TO = Trim$(mskOrgCode(C211_ORG_CODE_TO).Text)
         End If
         If Trim$(cboMonth(C211_YEAR_MONTH_FR).Text) <> "" Then
            Dim pTmpMonthFrR211 As String
            Dim pMonthFrR211 As Long
            
            Call GetIndexOfCboBudgetMonth(cboMonth(C211_YEAR_MONTH_FR), pTmpMonthFrR211)
            cls.YEAR_MONTH_FR = pTmpMonthFrR211
         End If
         If Trim$(cboMonth(C211_YEAR_MONTH_TO).Text) <> "" Then
            Dim pTmpMonthToR211 As String
            Dim pMonthToR211 As Long

            Call GetIndexOfCboBudgetMonth(cboMonth(C211_YEAR_MONTH_TO), pTmpMonthToR211)
            cls.YEAR_MONTH_TO = pTmpMonthToR211
         End If
         If Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text) <> "" Then
            cls.EQ_TYPE_CODE_FR = Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text)
         End If
         If Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_TO).Text) <> "" Then
            cls.EQ_TYPE_CODE_TO = Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_TO).Text)
         End If
         If Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_FR).Text) <> "" Then
            cls.RENT_GROUP_CODE_FR = Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_FR).Text)
         End If
         If Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_TO).Text) <> "" Then
            cls.RENT_GROUP_CODE_TO = Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_TO).Text)
         End If
         If Trim$(txtEqNum(C211_EQ_NUM_FR).Text) <> "" Then
            cls.EQ_NUM_FR = Trim$(txtEqNum(C211_EQ_NUM_FR).Text)
         End If
         If Trim$(txtEqNum(C211_EQ_NUM_TO).Text) <> "" Then
            cls.EQ_NUM_TO = Trim$(txtEqNum(C211_EQ_NUM_TO).Text)
         End If
         If Trim$(mskDohNo(C211_DOH_NO).Text) <> pFormatMachine Then
            cls.DOH_NO = Trim$(mskDohNo(C211_DOH_NO).Text)
         End If
         If Trim$(txtYearR211.Text) <> "" Then
            cls.EQ_YYYY = Trim$(txtYearR211.Text)
         End If
         
         If Len(txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text) > 0 Then
            If Len(txtEqTypeName(C211_EQ_TYPE_CODE_FR).Text) = 0 Then
               If Not GetEquipType(C211_EQ_TYPE_CODE_FR) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_FR = txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text
         End If
         If Len(txtEqTypeCode(C211_EQ_TYPE_CODE_TO).Text) > 0 Then
            If Len(txtEqTypeName(C211_EQ_TYPE_CODE_TO).Text) = 0 Then
               If Not GetEquipType(C211_EQ_TYPE_CODE_TO) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_TO = txtEqTypeCode(C211_EQ_TYPE_CODE_TO).Text
         End If
                
         If Len(txtEqGroupCode(C211_RENT_GROUP_CODE_FR).Text) > 0 Then
            If Len(txtEqGroupName(C211_RENT_GROUP_CODE_FR).Text) = 0 Then
               If Not GetEqRentGroup(C211_RENT_GROUP_CODE_FR, txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.RENT_GROUP_CODE_FR = txtEqGroupCode(C211_RENT_GROUP_CODE_FR).Text
         End If
         If Len(txtEqGroupCode(C211_RENT_GROUP_CODE_TO).Text) > 0 Then
            If Len(txtEqGroupName(C211_RENT_GROUP_CODE_TO).Text) = 0 Then
               If Not GetEqRentGroup(C211_RENT_GROUP_CODE_TO, txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.RENT_GROUP_CODE_TO = txtEqGroupCode(C211_RENT_GROUP_CODE_TO).Text
         End If
         
      Case "EMSR212"
'         Call validate_data_preview

         Set cls = New clsRptEMSR212
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         cls.DOC_DATE_FROM = DateDMY2YMD(mskDate(C212_DATE_FROM).Text)
         If mskDate(C212_DATE_TO).Text <> "__/__/____" Then
            cls.DOC_DATE_TO = DateDMY2YMD(mskDate(C212_DATE_TO).Text)
         Else
            cls.DOC_DATE_TO = ""
         End If

         If mskOrgCode(C212_ORG_FROM).Text <> "___-__" And Len(txtOrgName(C212_ORG_FROM).Text) > 0 Then
            cls.ORG_CODE_FROM = Left$(mskOrgCode(C212_ORG_FROM).Text, 3) & Right$(mskOrgCode(C212_ORG_FROM).Text, 2)
         End If
         If mskOrgCode(C212_ORG_TO).Text <> "___-__" And Len(txtOrgName(C212_ORG_TO).Text) > 0 Then
            cls.ORG_CODE_TO = Left$(mskOrgCode(C212_ORG_TO).Text, 3) & Right$(mskOrgCode(C212_ORG_TO).Text, 2)
         End If
         If mskOrgCode(C212_ORG_FROM).Text > mskOrgCode(C212_ORG_TO).Text Then
            Call MsgBox(GetMsg(Invalid_Data, lblOrg(C212_ORG_FROM).Caption, lblOrg(C212_ORG_FROM).Caption & "ต้องไม่มากกว่า" & lblOrg(C212_ORG_TO).Caption))
            mskOrgCode(C212_ORG_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "EMSR213"
'         Call validate_data_preview
         Set cls = New clsRptEMSR213
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         cls.DOC_DATE_FROM = DateDMY2YMD(mskDate(C212_DATE_FROM).Text)
         If mskDate(C212_DATE_TO).Text <> "__/__/____" Then
            cls.DOC_DATE_TO = DateDMY2YMD(mskDate(C212_DATE_TO).Text)
         Else
            cls.DOC_DATE_TO = ""
         End If

         If mskOrgCode(C212_ORG_FROM).Text <> "___-__" And Len(txtOrgName(C212_ORG_FROM).Text) > 0 Then
            cls.ORG_CODE_FROM = Left$(mskOrgCode(C212_ORG_FROM).Text, 3) & Right$(mskOrgCode(C212_ORG_FROM).Text, 2)
         End If
         If mskOrgCode(C212_ORG_TO).Text <> "___-__" And Len(txtOrgName(C212_ORG_TO).Text) > 0 Then
            cls.ORG_CODE_TO = Left$(mskOrgCode(C212_ORG_TO).Text, 3) & Right$(mskOrgCode(C212_ORG_TO).Text, 2)
         End If
         If mskOrgCode(C212_ORG_FROM).Text > mskOrgCode(C212_ORG_TO).Text Then
            Call MsgBox(GetMsg(Invalid_Data, lblOrg(C212_ORG_FROM).Caption, lblOrg(C212_ORG_FROM).Caption & "ต้องไม่มากกว่า" & lblOrg(C212_ORG_TO).Caption))
            mskOrgCode(C212_ORG_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "EMSR214"
'         Call validate_data_preview

         Set cls = New clsRptEMSR214
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
'            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
            cls.REPORT_NAME = "รายงานสรุปค่าเช่าเครื่องจักรกล"
         End If
         cls.LET_VSP = pVSP
         cls.BUDGET_YEAR = txtYear(C214_YEAR).Text
         
         cls.ORG_CODE_FROM = SmartIIf(mskOrgCode(C214_ORG_FROM) <> gConstOrgFormat, Format_Org(mskOrgCode(C214_ORG_FROM).Text, False), "")
         cls.ORG_CODE_TO = SmartIIf(mskOrgCode(C214_ORG_TO) <> gConstOrgFormat, Format_Org(mskOrgCode(C214_ORG_TO).Text, False), "")
         
         If GetLenght(txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text) > 0 Then
            cls.EQ_TYPE_CODE_FROM = Trim$(txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text)
         End If
         
         If GetLenght(txtEqTypeCode(C214_EQ_TYPE_CODE_TO).Text) > 0 Then
            cls.EQ_TYPE_CODE_TO = Trim$(txtEqTypeCode(C214_EQ_TYPE_CODE_TO).Text)
         End If
         
         If GetLenght(txtEqGroupCode(C214_EQ_GROUP_CODE_FROM).Text) > 0 Then
            cls.EQ_GROUP_CODE_FROM = Trim$(txtEqGroupCode(C214_EQ_GROUP_CODE_FROM).Text)
         End If
         
         If GetLenght(txtEqGroupCode(C214_EQ_GROUP_CODE_TO).Text) > 0 Then
            cls.EQ_GROUP_CODE_TO = Trim$(txtEqGroupCode(C214_EQ_GROUP_CODE_TO).Text)
         End If
         
         If GetLenght(txtEqNum(C214_EQ_NUM_FROM).Text) > 0 Then
            cls.EQ_NUM_FROM = Trim$(txtEqNum(C214_EQ_NUM_FROM).Text)
         End If
         
         If GetLenght(txtEqNum(C214_EQ_NUM_TO).Text) > 0 Then
            cls.EQ_NUM_TO = Trim$(txtEqNum(C214_EQ_NUM_TO).Text)
         End If
         
         'Year Month
         If cboMonth(C214_MONTH_FROM).listindex > 0 Then
            Call GetIndexOfCboBudgetMonth(cboMonth(C214_MONTH_FROM), tmpData)
            cls.YEAR_MONTH_FROM = IIf(val(tmpData) < 10, Trim$(txtYear(C214_YEAR).Text), val(txtYear(C214_YEAR).Text) - 1) & tmpData
         Else
            cls.YEAR_MONTH_FROM = Trim$(str(val(txtYear(C214_YEAR).Text) - 1)) & "10"
         End If
         
         If cboMonth(C214_MONTH_TO).listindex > 0 Then
            Call GetIndexOfCboBudgetMonth(cboMonth(C214_MONTH_TO), tmpData)
            cls.YEAR_MONTH_TO = IIf(val(tmpData) < 10, Trim$(txtYear(C214_YEAR).Text), val(txtYear(C214_YEAR).Text) - 1) & tmpData
         Else
            cls.YEAR_MONTH_TO = Trim$(str(val(txtYear(C214_YEAR).Text))) & "09"
         End If
         
'         If cboMonth(C214_MONTH_FROM).listindex < 1 And cboMonth(C214_MONTH_TO).listindex < 1 Then
'            cls.MONTH_FROM = 10
'            cls.YEAR_FROM = val(txtYear(C214_YEAR).Text) - 1
'            cls.MONTH_TO = 9
'            cls.YEAR_TO = val(txtYear(C214_YEAR).Text)
'         Else
'            If cboMonth(C214_MONTH_FROM).listindex < 4 Then
'               cls.MONTH_FROM = cboMonth(C214_MONTH_FROM).listindex + 9
'            Else
'               cls.MONTH_FROM = "0" & (cboMonth(C214_MONTH_FROM).listindex - 3)
'            End If
'            cls.YEAR_FROM = val(txtYear(C202_YEAR_FROM).Text)
'            If cboMonth(C214_MONTH_TO).listindex < 4 Then
'               cls.MONTH_TO = cboMonth(C214_MONTH_TO).listindex + 9
'            Else
'               cls.MONTH_TO = "0" & (cboMonth(C214_MONTH_TO).listindex - 3)
'            End If
'            cls.YEAR_TO = val(txtYear(C202_YEAR_TO).Text)
'         End If
         
         
         If (mskDohNo(C214_DOH_NO).Text <> gConstMachineFormat8 And gCurrBudgetEquipType = gBudgetEquipType.Gov_Code) _
         Or (mskDohNo(C214_DOH_NO).Text <> gConstMachineFormat9 And gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code) Then
            cls.DOH_NO = Format_Machine(mskDohNo(C214_DOH_NO).Text, False)
         End If
         
         If GetLenght(txtYearR214.Text) <> 0 Then
            cls.YEAR = txtYearR214.Text
         End If
         
         If optServiceOption(0).value = True Then
            cls.SERVICE_OPTION = "1"
         ElseIf optServiceOption(1).value = True Then
            cls.SERVICE_OPTION = "2"
         End If
         
         cls.RENTER_TYPE = GetRenterTypeCode(cboRenterType(C214_RENTER_TYPE))
         cls.RENTER_NAME = Trim$(txtRenterName(C214_RENTER_NAME).Text)
         
         If Len(txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text) > 0 Then
            If Len(txtEqTypeName(C214_EQ_TYPE_CODE_FROM).Text) = 0 Then
               If Not GetEquipType(C214_EQ_TYPE_CODE_FROM) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_FROM = txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text
         End If
         If Len(txtEqTypeCode(C214_EQ_TYPE_CODE_TO).Text) > 0 Then
            If Len(txtEqTypeName(C214_EQ_TYPE_CODE_TO).Text) = 0 Then
               If Not GetEquipType(C214_EQ_TYPE_CODE_TO) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_TYPE_CODE_TO = txtEqTypeCode(C214_EQ_TYPE_CODE_TO).Text
         End If
                
         If Len(txtEqGroupCode(C214_EQ_GROUP_CODE_FROM).Text) > 0 Then
            If Len(txtEqGroupName(C214_EQ_GROUP_CODE_FROM).Text) = 0 Then
               If Not GetEqRentGroup(C214_EQ_GROUP_CODE_FROM, txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_GROUP_CODE_FROM = txtEqGroupCode(C214_EQ_GROUP_CODE_FROM).Text
         End If
         If Len(txtEqGroupCode(C214_EQ_GROUP_CODE_TO).Text) > 0 Then
            If Len(txtEqGroupName(C214_EQ_GROUP_CODE_TO).Text) = 0 Then
               If Not GetEqRentGroup(C214_EQ_GROUP_CODE_TO, txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text) Then
                  GoTo BEFORE_EXIT
               End If
            End If
            cls.EQ_GROUP_CODE_TO = txtEqGroupCode(C214_EQ_GROUP_CODE_TO).Text
         End If
         
         If cboDataTypeR214.listindex = 0 Then
            cls.DATA_TYPE = "R"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่า"
         ElseIf cboDataTypeR214.listindex = 1 Then
            cls.DATA_TYPE = "M"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการใช้"
         Else
            cls.DATA_TYPE = "A"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่าและใช้"
         End If
         
      Case "EMSR215"
         pTmp1 = ""
         If rdbOrderBy(C215_ORDER_BY_ORG).value Then
            Set cls = New clsRptEMSR215_1
         Else
            Set cls = New clsRptEMSR215_2
         End If
         
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
               If rdbOrderBy(C215_ORDER_BY_ORG).value = True Then
                  cls.LET_REPORT_NAME = "รายงานค่าเช่าเครื่องจักรกล แยกตามเครื่องจักรกล"
               Else
                  cls.LET_REPORT_NAME = "รายงานค่าเช่าเครื่องจักรกล แยกตามผู้เช่า"
               End If
         End If
         cls.LET_VSP = pVSP
         
         If rdbOrderBy(C215_ORDER_BY_ORG).value Then
            cls.SERVICE_OPTION_1 = CONST_SERVICE_OPTION_1_1
         Else
            cls.SERVICE_OPTION_1 = CONST_SERVICE_OPTION_1_2
         End If

         cls.BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
         cls.BUDGET_YEAR = Trim$(txtYear(C215_BUDGET_YEAR).Text)
         If Trim$(mskOrgCode(C215_ORG_CODE_FR).Text) <> "" Then
            cls.ORG_CODE_FR = Trim$(mskOrgCode(C215_ORG_CODE_FR).Text)
         End If
         If Trim$(mskOrgCode(C215_ORG_CODE_TO).Text) <> "" Then
            cls.ORG_CODE_TO = Trim$(mskOrgCode(C215_ORG_CODE_TO).Text)
         End If

         If Trim$(cboMonth(C215_MONTH_FR).Text) <> "" Then
            Call GetIndexOfCboBudgetMonth(cboMonth(C215_MONTH_FR), pTmp1)
            cls.YEAR_MONTH_FR = Trim$(txtYear(C215_YEAR_FR).Text) & pTmp1
         End If
         If Trim$(cboMonth(C215_MONTH_TO).Text) <> "" Then
            Call GetIndexOfCboBudgetMonth(cboMonth(C215_MONTH_TO), pTmp1)
            cls.YEAR_MONTH_TO = Trim$(txtYear(C215_YEAR_TO).Text) & pTmp1
         End If

         If rdbOrderBy(C215_ORDER_BY_RENTER).value Then
            pSSS = ""
            If Trim$(cboRenterType(C215_RENTER_TYPE).Text) <> "" Then
               pSSS = GetRenterTypeCode(cboRenterType(C215_RENTER_TYPE))
               cls.RENTER_TYPE = pSSS
            End If
            If Trim$(txtRenterName(C215_RENTER_NAME).Text) <> "" Then
               cls.RENTER_NAME = Trim$(txtRenterName(C215_RENTER_NAME).Text)
            End If
            If Trim$(txtRenterCode.Text) <> "" Then
               cls.RENTER_CODE = Trim$(txtRenterCode.Text)
            End If
         End If
      
         If cboDataType.listindex = 0 Then
            cls.DATA_TYPE = "R"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่า"
         ElseIf cboDataType.listindex = 1 Then
            cls.DATA_TYPE = "M"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการใช้"
         Else
            cls.DATA_TYPE = "A"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่าและใช้"
         End If
      
      Case "EMSR216" ' ใช้รวมกับ EMSR215
         pTmp1 = ""
         If rdbOrderBy(C215_ORDER_BY_ORG).value Then
            Set cls = New clsRptEMSR216_1
         Else
            Set cls = New clsRptEMSR216_2
         End If

         Set pVSP = frmPreview.mSVSP
          If Not treeReport.SelectedItem Is Nothing Then
'            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
'            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
               If rdbOrderBy(C215_ORDER_BY_ORG).value = True Then
                  cls.LET_REPORT_NAME = "รายงานค่าเช่าเครื่องจักรกลที่ยืมมาให้เช่า แยกตามเครื่องจักรกล"
               Else
                  cls.LET_REPORT_NAME = "รายงานค่าเช่าเครื่องจักรกลที่ยืมมาให้เช่า แยกตามผู้เช่า"
               End If
         End If
         cls.LET_VSP = pVSP

         If rdbOrderBy(C215_ORDER_BY_ORG).value Then
            cls.SERVICE_OPTION_1 = CONST_SERVICE_OPTION_1_1
         Else
            cls.SERVICE_OPTION_1 = CONST_SERVICE_OPTION_1_2
         End If

         cls.BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
         cls.BUDGET_YEAR = Trim$(txtYear(C215_BUDGET_YEAR).Text)
         If Trim$(mskOrgCode(C215_ORG_CODE_FR).Text) <> "" Then
            cls.ORG_CODE_FR = Trim$(mskOrgCode(C215_ORG_CODE_FR).Text)
         End If
         If Trim$(mskOrgCode(C215_ORG_CODE_TO).Text) <> "" Then
            cls.ORG_CODE_TO = Trim$(mskOrgCode(C215_ORG_CODE_TO).Text)
         End If
            
         
         If Trim$(cboMonth(C215_MONTH_FR).Text) <> "" Then
            Call GetIndexOfCboBudgetMonth(cboMonth(C215_MONTH_FR), pTmp1)
            cls.YEAR_MONTH_FR = Trim$(txtYear(53).Text) & pTmp1
         End If
         If Trim$(cboMonth(C215_MONTH_TO).Text) <> "" Then
            Call GetIndexOfCboBudgetMonth(cboMonth(C215_MONTH_TO), pTmp1)
            cls.YEAR_MONTH_TO = Trim$(txtYear(54).Text) & pTmp1
         End If

         If rdbOrderBy(C215_ORDER_BY_RENTER).value Then
            Dim pSSS2 As String
            If Trim$(cboRenterType(C215_RENTER_TYPE).Text) <> "" Then
               pSSS2 = GetRenterTypeCode(cboRenterType(C215_RENTER_TYPE))
               cls.RENTER_TYPE = pSSS2
            End If
            If Trim$(txtRenterName(C215_RENTER_NAME).Text) <> "" Then
               cls.RENTER_NAME = Trim$(txtRenterName(C215_RENTER_NAME).Text)
            End If
            If Trim$(txtRenterCode.Text) <> "" Then
               cls.RENTER_CODE = Trim$(txtRenterCode.Text)
            End If
         End If
         
          If cboDataType.listindex = 0 Then
            cls.DATA_TYPE = "R"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่า"
         ElseIf cboDataType.listindex = 1 Then
            cls.DATA_TYPE = "M"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการใช้"
         Else
            cls.DATA_TYPE = "A"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่าและใช้"
         End If
      
   
      Case "EMSR217"
         Call validate_data_preview

         Set cls = New clsRptEMSR217
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         
         cls.CON_DATE_FROM = DateDMY2YMD(mskDate(C217_CON_DATE_FROM).Text)
         If mskDate(C217_CON_DATE_TO).Text <> gConstMskDate Then
            cls.CON_DATE_TO = DateDMY2YMD(mskDate(C217_CON_DATE_TO).Text)
         Else
            cls.CON_DATE_TO = DateDMY2YMD(mskDate(C217_CON_DATE_FROM).Text)
         End If
         
         If mskOrgCode(C217_RENT_ORG_FROM).Text <> gConstOrgFormat And Len(txtOrgName(C217_RENT_ORG_FROM).Text) > 0 Then
            cls.RENT_ORG_FROM = Replace(mskOrgCode(C217_RENT_ORG_FROM).Text, "-", "")
         End If
         If mskOrgCode(C217_RENT_ORG_TO).Text <> gConstOrgFormat And Len(txtOrgName(C217_RENT_ORG_TO).Text) > 0 Then
            cls.RENT_ORG_TO = Replace(mskOrgCode(C217_RENT_ORG_TO).Text, "-", "")
         End If
         
         If Trim$(mskDohNo(C217_DOH_ID).Text) <> pFormatMachine Then
            Dim sDohId As String
            Call GetDataDohId(C217_DOH_ID, sDohId, False)
            cls.DOH_ID = sDohId
         End If
   
   
      Case "EMSR218"
         Call validate_data_preview
         Load frmPreview
         
         Set cls = New clsRptEMSR218
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
            inDot = InStr(1, treeReport.SelectedItem.Text, ".")
            cls.LET_REPORT_NAME = Mid$(treeReport.SelectedItem.Text, inDot + 1)
         End If
         cls.LET_VSP = pVSP
         cls.LET_SEND_DATE_FR = DateDMY2YMD(mskDate(C218_SEND_DATE_FR).Text)
         cls.LET_SEND_DATE_TO = DateDMY2YMD(mskDate(C218_SEND_DATE_TO).Text)
         cls.LET_RENT_ORG_ID = mskOrgCode(C218_RENT_ORG_ID).tag
         cls.LET_RENT_ORG_CODE = mskOrgCode(C218_RENT_ORG_ID).Text
         cls.LET_RENT_ORG_NAME = txtOrgName(C218_RENT_ORG_ID).Text
         cls.INV_FLAG = EncodeInvFlag(cboInvFlag.listindex)
   
   
      Case "EMSR219" ' ใช้เงื่อนไขร่วมกับ EMSR215 แต่แยก class report
         pTmp1 = ""
         If rdbOrderBy(C215_ORDER_BY_ORG).value Then
            Set cls = New clsRptEMSR219_1
         Else
            Set cls = New clsRptEMSR219_2
         End If
         
         Set pVSP = frmPreview.mSVSP
         If Not treeReport.SelectedItem Is Nothing Then
               If rdbOrderBy(C215_ORDER_BY_ORG).value = True Then
                  cls.LET_REPORT_NAME = "รายงานค่าเช่าเครื่องจักรกล แยกตามเครื่องจักรกล"
               Else
                  cls.LET_REPORT_NAME = "รายงานค่าเช่าเครื่องจักรกล แยกตามผู้เช่า"
               End If
         End If
         cls.LET_VSP = pVSP
         
         If rdbOrderBy(C215_ORDER_BY_ORG).value Then
            cls.SERVICE_OPTION_1 = CONST_SERVICE_OPTION_1_1
         Else
            cls.SERVICE_OPTION_1 = CONST_SERVICE_OPTION_1_2
         End If

         cls.BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
         cls.BUDGET_YEAR = Trim$(txtYear(C215_BUDGET_YEAR).Text)
         If Trim$(mskOrgCode(C215_ORG_CODE_FR).Text) <> "" Then
            cls.ORG_CODE_FR = Trim$(mskOrgCode(C215_ORG_CODE_FR).Text)
         End If
         If Trim$(mskOrgCode(C215_ORG_CODE_TO).Text) <> "" Then
            cls.ORG_CODE_TO = Trim$(mskOrgCode(C215_ORG_CODE_TO).Text)
         End If

         If Trim$(cboMonth(C215_MONTH_FR).Text) <> "" Then
            Call GetIndexOfCboBudgetMonth(cboMonth(C215_MONTH_FR), pTmp1)
            cls.YEAR_MONTH_FR = Trim$(txtYear(C215_YEAR_FR).Text) & pTmp1
         End If
         If Trim$(cboMonth(C215_MONTH_TO).Text) <> "" Then
            Call GetIndexOfCboBudgetMonth(cboMonth(C215_MONTH_TO), pTmp1)
            cls.YEAR_MONTH_TO = Trim$(txtYear(C215_YEAR_TO).Text) & pTmp1
         End If

         If rdbOrderBy(C215_ORDER_BY_RENTER).value Then
            If Trim$(cboRenterType(C215_RENTER_TYPE).Text) <> "" Then
               pSSS = GetRenterTypeCode(cboRenterType(C215_RENTER_TYPE))
               cls.RENTER_TYPE = pSSS
            End If
            If Trim$(txtRenterName(C215_RENTER_NAME).Text) <> "" Then
               cls.RENTER_NAME = Trim$(txtRenterName(C215_RENTER_NAME).Text)
            End If
            If Trim$(txtRenterCode.Text) <> "" Then
               cls.RENTER_CODE = Trim$(txtRenterCode.Text)
            End If
         End If
      
         If cboDataType.listindex = 0 Then
            cls.DATA_TYPE = "R"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่า"
         ElseIf cboDataType.listindex = 1 Then
            cls.DATA_TYPE = "M"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการใช้"
         Else
            cls.DATA_TYPE = "A"
            cls.DATA_TYPE_NAME = "แสดงข้อมูลการเช่าและใช้"
         End If
   End Select
   
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   If mCurrent_Key_Report = "EMSR215" Then
      If txtYear(52).Text <> "" Then
         If cboMonth(53).Text <> "" Then
            If cboMonth(54).Text = "" Or cboMonth(54).Text = cboMonth(53).Text Then
               If mskOrgCode(53).Text <> ClearMskEd(mskOrgCode(53)) Then
                  If mskOrgCode(54).Text = mskOrgCode(53).Text Then
                     frm.BUDGETYEAR = txtYear(52).Text
                     frm.RentOrgId = mskOrgCode(53).tag
                     Call GetIndexOfCboBudgetMonth(cboMonth(53), tmpData)
                     frm.RptMonth = tmpData
                     frm.RptYear = txtYear(53).Text
                     Load frm
                     
                     frm.show vbModal
                     If frm.mCancel Then GoTo BEFORE_EXIT
                     
                     cls.CreateName = frm.CreateName
                     cls.CreatePos = frm.CreatePos
                     cls.createDate = frm.createDate
                     cls.VerifyName = frm.VerifyName
                     cls.VerifyPos = frm.VerifyPos
                     cls.verifyDate = frm.verifyDate
                  End If
               End If
            End If
         End If
      End If
   
   ElseIf mCurrent_Key_Report = "EMSR219" Then
      If mskOrgCode(53).Text <> ClearMskEd(mskOrgCode(53)) Then
         If mskOrgCode(54).Text = mskOrgCode(53).Text Then
            frm.BUDGETYEAR = txtYear(52).Text
            frm.RentOrgId = mskOrgCode(53).tag
            'Call GetIndexOfCboBudgetMonth(cboMonth(53), tmpData)
            frm.RptMonth = Mid$(gCurrentDate, 6, 2)
            frm.RptYear = Mid$(gCurrentDate, 1, 4) + 543
            Load frm
            
            frm.show vbModal
            If frm.mCancel Then GoTo BEFORE_EXIT
            
            cls.CreateName = frm.CreateName
            cls.CreatePos = frm.CreatePos
            cls.createDate = frm.createDate
            cls.VerifyName = frm.VerifyName
            cls.VerifyPos = frm.VerifyPos
            cls.verifyDate = frm.verifyDate
         End If
      End If
   End If
   
   Screen.MousePointer = vbHourglass
   pSuccess = cls.PrintReport
   If pSuccess Then
      If (flagPrint = False) Then
           Call Openform_Child(frmPreview, frmMain.hwnd, True)
      Else
         Set frmPrintDialog.vsPrinterObject = frmPreview.mSVSP.VSPrinterObj
         mLock.UnlockUI
         frmPrintDialog.show vbModal
      End If
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   
   
   ProcessReport = True

BEFORE_EXIT:
   Unload frm
   If Not frmPreview Is Nothing Then
      Call frmPreview.mSVSP.CloseSaveFile
      Set frmPreview = Nothing
   End If
   If Not cls Is Nothing Then Set cls = Nothing
   Exit Function
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not cls Is Nothing Then Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ProcessReport")
   Err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function

Private Function validate_data_preview() As Boolean
On Error GoTo ErrHandle
   Dim sCompare As Long
   Dim isPassed As Boolean
   Dim GroupCodeTemp As String
   
   isPassed = False
   
   
   Select Case mCurrent_Key_Report
      Case "EMSR201"
         isPassed = ValidateEMSR201
      Case "EMSR202"
         isPassed = ValidateEMSR202
      Case "EMSR203"
         isPassed = ValidateEMSR203
      Case "EMSR204"
         isPassed = ValidateEMSR204
      Case "EMSR205"
         isPassed = ValidateEMSR205
      Case "EMSR206"
         isPassed = ValidateEMSR206
      Case "EMSR207"
         isPassed = ValidateEMSR207
      Case "EMSR208"
         isPassed = ValidateEMSR208
      Case "EMSR209"
         isPassed = ValidateEMSR209
      Case "EMSR210"
         isPassed = ValidateEMSR210
      Case "EMSR211"
         isPassed = ValidateEMSR211
      Case "EMSR212"
         isPassed = ValidateEMSR212
      Case "EMSR213"
         isPassed = ValidateEMSR213
      Case "EMSR214"
         isPassed = ValidateEMSR214
      Case "EMSR215"
         isPassed = ValidateEMSR215
      Case "EMSR216"
         isPassed = ValidateEMSR216
      Case "EMSR217"
         isPassed = ValidateEMSR217
      Case "EMSR218"
         isPassed = ValidateEMSR218
      Case "EMSR219"
         isPassed = ValidateEMSR219
      
   End Select
   validate_data_preview = isPassed

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validate_data_preview")
   Err.Raise gErrhandler.LastErrNo, "validate_data_preview", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR201() As Boolean
On Error GoTo ErrHandle
         ValidateEMSR201 = False
'        fraReport(1).Visible = True
         If Trim$(mskOrgCode(1).Text) = gConstOrgFormat Then
            mskOrgCode(1).Text = Trim$(mskOrgCode(0))
         End If
         
         If Trim$(txtEqTypeCode(9).Text) = "" Then
            txtEqTypeCode(9).Text = Trim$(txtEqTypeCode(8).Text)
         End If
         
         If Not Validate_Date(mskDate(C201_DATE_FROM).Text, True, , lblDate(C201_DATE_FROM).Caption, True, False) Then
            mskDate(C201_DATE_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not Validate_Date(mskDate(C201_DATE_TO), False, , lblDate(C201_DATE_TO).Caption, True, False) Then
            mskDate(C201_DATE_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateDateFromTo(mskDate(C201_DATE_FROM).Text, mskDate(C201_DATE_TO).Text, _
                                 lblDate(C201_DATE_FROM).Caption, lblDate(C201_DATE_TO).Caption, False) Then
            mskDate(C201_DATE_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(C201_DATE_TO).Text <> gConstMskDate Then
            If GetBudgetYear(mskDate(C201_DATE_FROM).Text) <> GetBudgetYear(mskDate(C201_DATE_TO).Text) Then
               Call MsgBox(GetMsg(Invalid_Data, "ช่วงวันที่ ", " กรุณาระบุให้อยู่ในปีงบประมาณเดียวกัน"), vbExclamation, MSG_TITLE_EXCLAMATION)
               mskDate(C201_DATE_FROM).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If mskOrgCode(C201_ORG_FROM).Text <> gConstOrgFormat Then
            If Len(txtOrgName(C201_ORG_FROM).Text) = 0 Then
               Call GetDataOrg(C201_ORG_FROM)
            End If
         End If
         If mskOrgCode(C201_ORG_TO).Text <> gConstOrgFormat Then
            If Len(txtOrgName(C201_ORG_TO).Text) = 0 Then
               Call GetDataOrg(C201_ORG_TO)
            End If
         End If

         If Not Validate_MskOrgAddress(mskOrgCode(C201_ORG_FROM), False, lblOrg(C201_ORG_FROM).Caption) Then
            GoTo BEFORE_EXIT
         End If
         If mskOrgCode(C201_ORG_FROM).Text <> "___-__" Then
            If Len(txtOrgName(C201_ORG_FROM).Text) = 0 Then
               Call GetDataOrg(C201_ORG_FROM)
            End If
         End If
         If Not Validate_MskOrgAddress(mskOrgCode(C201_ORG_TO), False, lblOrg(C201_ORG_TO).Caption) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckOrgFromTo(mskOrgCode(C201_ORG_FROM).Text, mskOrgCode(C201_ORG_TO).Text, _
                        lblEqType(C201_ORG_FROM).Caption, lblEqType(C201_ORG_TO).Caption) Then
            mLock.UnlockUI
            mskOrgCode(C201_ORG_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckOrgFromTo(txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).Text, txtEqTypeCode(C201_EQ_TYPE_CODE_TO).Text, _
                        lblEqType(C201_EQ_TYPE_CODE_FROM).Caption, lblEqType(C201_EQ_TYPE_CODE_FROM).Caption) Then
            mLock.UnlockUI
            txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckOrgFromTo(txtEqGroupCode(C201_EQ_TYPE_CODE_FROM).Text, txtEqGroupCode(C201_EQ_TYPE_CODE_TO).Text, _
                        lblEqGroup(C201_EQ_TYPE_CODE_FROM).Caption, lblEqGroup(C201_EQ_TYPE_CODE_TO).Caption) Then
            mLock.UnlockUI
            txtEqGroupCode(C201_EQ_TYPE_CODE_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
         ValidateEMSR201 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR201")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR201", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR202() As Boolean
On Error GoTo ErrHandle
   ValidateEMSR202 = False
   'fraReport(0).Visible = True
   
   If Not ValidateBudgetMonthYear(C202_MONTH_FROM, C202_YEAR_FROM, C202_MONTH_TO, C202_YEAR_TO, C202_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCode(11).Text) = gConstOrgFormat Then
      mskOrgCode(11).Text = Trim$(mskOrgCode(10).Text)
   End If
   
   If mskOrgCode(C202_ORG_FROM).Text <> "___-__" Then
      If Len(txtOrgName(C202_ORG_FROM).Text) = 0 Then
         If Not GetDataOrg(C202_ORG_FROM, True) Then
            mLock.UnlockUI
            mskOrgCode(C202_ORG_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mskOrgCode(C202_ORG_TO).Text <> "___-__" Then
      If Len(txtOrgName(C202_ORG_TO).Text) = 0 Then
         If Not GetDataOrg(C202_ORG_TO, True) Then
            mLock.UnlockUI
            mskOrgCode(C202_ORG_TO).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not Validate_MskOrgAddress(mskOrgCode(C202_ORG_FROM), True, lblOrg(C202_ORG_FROM).Caption) Then
      mskOrgCode(C202_ORG_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskOrgAddress(mskOrgCode(C202_ORG_TO), True, lblOrg(C202_ORG_TO).Caption) Then
      mskOrgCode(C202_ORG_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckOrgFromTo(mskOrgCode(C202_ORG_FROM).Text, mskOrgCode(C202_ORG_TO).Text, _
                         lblOrg(C202_ORG_FROM).Caption, lblOrg(C202_ORG_TO).Caption) Then
         mskOrgCode(C202_ORG_FROM).SetFocus
         GoTo BEFORE_EXIT
   End If
   
   ValidateEMSR202 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR202")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR202", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR203() As Boolean
On Error GoTo ErrHandle
   ValidateEMSR203 = False
   'fraReport(2).Visible = True
   
   If Not ValidateBudgetMonthYear(C203_MONTH_FROM, C203_YEAR_FROM, C203_MONTH_TO, C203_YEAR_TO, C203_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCode(13).Text) = gConstOrgFormat Then
      mskOrgCode(13).Text = Trim$(mskOrgCode(12).Text)
   End If
   
   If Trim$(txtEqTypeCode(3).Text) = "" Then
      txtEqTypeCode(3).Text = Trim$(txtEqTypeCode(2).Text)
   End If
        
   If mskOrgCode(C203_ORG_FROM).Text <> "___-__" Then
      If Len(txtOrgName(C203_ORG_FROM).Text) = 0 Then
         If Not GetDataOrg(C203_ORG_FROM, True) Then
            mLock.UnlockUI
            mskOrgCode(C203_ORG_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mskOrgCode(C203_ORG_TO).Text <> "___-__" Then
      If Len(txtOrgName(C203_ORG_TO).Text) = 0 Then
         If Not GetDataOrg(C203_ORG_TO, True) Then
            mLock.UnlockUI
            mskOrgCode(C203_ORG_TO).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not Validate_MskOrgAddress(mskOrgCode(C203_ORG_FROM), False, lblOrg(C203_ORG_FROM).Caption) Then
      mskOrgCode(C203_ORG_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskOrgAddress(mskOrgCode(C203_ORG_TO), False, lblOrg(C203_ORG_TO).Caption) Then
      mskOrgCode(C203_ORG_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckOrgFromTo(mskOrgCode(C203_ORG_FROM).Text, mskOrgCode(C203_ORG_TO).Text, _
                         lblOrg(C203_ORG_FROM).Caption, lblOrg(C203_ORG_TO).Caption) Then
         mskOrgCode(C203_ORG_FROM).SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtEqYYYY(C203_EQ_YYYY).Text) <> "") Then
      If Len(Trim$(txtEqYYYY(C203_EQ_YYYY).Text)) <> 4 Then
         Call MsgBox(GetMsg(Invalid_Data, lblEqYYYY(C203_EQ_YYYY).Caption, "ปี ค.ศ. ต้องเป็นตัวเลข 4 หลัก"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtEqYYYY(C203_EQ_YYYY).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateEMSR203 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR203")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR203", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR204() As Boolean
On Error GoTo ErrHandle

   ValidateEMSR204 = False
   'fraReport(10).Visible = True
   
   If Not ValidateBudgetMonthYear(C204_MONTH_FROM, C204_YEAR_FROM, C204_MONTH_TO, C204_YEAR_TO, C204_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEqTypeCode(15).Text) = "" Then
      txtEqTypeCode(15).Text = Trim$(txtEqTypeCode(16).Text)
   End If

   ValidateEMSR204 = True
         
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR204")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR204", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR205() As Boolean
On Error GoTo ErrHandle
   ValidateEMSR205 = False
   'fraReport(3).Visible = True
   
   If Not ValidateBudgetMonthYear(C205_MONTH_FROM, C205_YEAR_FROM, C205_MONTH_TO, C205_YEAR_TO, C205_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCode(7).Text) = gConstOrgFormat Then
      mskOrgCode(7).Text = Trim$(mskOrgCode(6).Text)
   End If
   
   If Len(Trim$(txtYear(C205_YEAR).Text)) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, lblYear(C205_YEAR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(C205_YEAR).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Year(txtYear(C205_YEAR).Text) Then
         If txtYear(C205_YEAR).Enabled Then txtYear(C205_YEAR).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskOrgCode(C205_ORG_FROM).Text <> "___-__" Then
      If Len(txtOrgName(C205_ORG_FROM).Text) = 0 Then
         If Not GetDataOrg(C205_ORG_FROM) Then
            mskOrgCode(C205_ORG_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mskOrgCode(C205_ORG_TO).Text <> "___-__" Then
      If Len(txtOrgName(C205_ORG_TO).Text) = 0 Then
         If Not GetDataOrg(C205_ORG_TO) Then
            mskOrgCode(C205_ORG_TO).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not Validate_MskOrgAddress(mskOrgCode(C205_ORG_FROM), False, lblOrg(C205_ORG_FROM).Caption) Then
      GoTo BEFORE_EXIT
   End If
   If Not Validate_MskOrgAddress(mskOrgCode(C205_ORG_TO), False, lblOrg(C205_ORG_TO).Caption) Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateEMSR205 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR205")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR205", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR206() As Boolean
On Error GoTo ErrHandle
Dim GroupCodeTemp As String

   ValidateEMSR206 = False
   'fraReport(4).Visible = True
   GroupCodeTemp = ""
         
   If Not ValidateBudgetMonthYear(C206_MONTH_FROM, C206_YEAR_FROM, C206_MONTH_TO, C206_YEAR_TO, C206_YEAR) Then
      GoTo BEFORE_EXIT
   End If
    
   If Trim$(txtEqTypeCode(5).Text) = "" Then
      If Trim$(txtEqGroupCode(4).Text) <> "" Then
         GroupCodeTemp = Trim$(txtEqGroupCode(4).Text)
      End If
      txtEqTypeCode(5).Text = Trim$(txtEqTypeCode(4).Text)
   End If
         
   If Trim$(txtEqGroupCode(4).Text) = "" Then
      If GroupCodeTemp <> "" Then
         txtEqGroupCode(4).Text = GroupCodeTemp
      Else
         txtEqGroupCode(4).Text = Trim$(txtEqGroupCode(5).Text)
      End If
   End If
         
   If (Trim$(txtEqGroupCode(C206_RENT_GROUP_CODE_FR).Text) <> "") Then
      If Not GetEqRentGroup(C206_RENT_GROUP_CODE_FR, txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).Text) Then
         txtEqGroupCode(C206_RENT_GROUP_CODE_FR).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If (Trim$(txtEqGroupCode(C206_RENT_GROUP_CODE_TO).Text) <> "") Then
      If Not GetEqRentGroup(C206_RENT_GROUP_CODE_TO, txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).Text) Then
         txtEqGroupCode(C206_RENT_GROUP_CODE_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtEqGroupCode(C206_RENT_GROUP_CODE_FR).Text) = "" And Trim$(txtEqGroupCode(C206_RENT_GROUP_CODE_TO).Text) <> "" Then
      Call MsgBox(GetMsg(Missing_Data, lblEqGroup(C206_RENT_GROUP_CODE_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtEqGroupCode(C206_RENT_GROUP_CODE_FR).SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateEMSR206 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR206")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR206", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR207() As Boolean
On Error GoTo ErrHandle
Dim GroupCodeTemp As String

   ValidateEMSR207 = False
   'fraReport(4).Visible = True
   GroupCodeTemp = ""
   
   If Not ValidateBudgetMonthYear(C207_MONTH_FROM, C207_YEAR_FROM, C207_MONTH_TO, C207_YEAR_TO, C207_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEqTypeCode(5).Text) = "" Then
      If Trim$(txtEqGroupCode(4).Text) <> "" Then
         GroupCodeTemp = Trim$(txtEqGroupCode(4).Text)
      End If
      txtEqTypeCode(5).Text = Trim$(txtEqTypeCode(4).Text)
   End If
   
   If Trim$(txtEqGroupCode(4).Text) = "" Then
      If GroupCodeTemp <> "" Then
         txtEqGroupCode(4).Text = GroupCodeTemp
      Else
         txtEqGroupCode(4).Text = Trim$(txtEqGroupCode(5).Text)
      End If
   End If

   If Len(Trim$(txtYear(C207_YEAR).Text)) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, lblYear(C207_YEAR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(C207_YEAR).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Year(txtYear(C207_YEAR).Text) Then
         If txtYear(C207_YEAR).Enabled Then txtYear(C207_YEAR).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If (Trim$(txtEqGroupCode(C207_RENT_GROUP_CODE_FR).Text) <> "") Then
      If Not GetEqRentGroup(C207_RENT_GROUP_CODE_FR, txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).Text) Then
         txtEqGroupCode(C207_RENT_GROUP_CODE_FR).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If (Trim$(txtEqGroupCode(C207_RENT_GROUP_CODE_TO).Text) <> "") Then
      If Not GetEqRentGroup(C207_RENT_GROUP_CODE_TO, txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).Text) Then
         txtEqGroupCode(C207_RENT_GROUP_CODE_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtEqGroupCode(C207_RENT_GROUP_CODE_FR).Text) = "" And Trim$(txtEqGroupCode(C207_RENT_GROUP_CODE_TO).Text) <> "" Then
      Call MsgBox(GetMsg(Missing_Data, lblEqGroup(C207_RENT_GROUP_CODE_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtEqGroupCode(C207_RENT_GROUP_CODE_FR).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateEMSR207 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR207")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR207", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR208() As Boolean
On Error GoTo ErrHandle

   ValidateEMSR208 = False
   
   'fraReport(3).Visible = True
   If Not ValidateBudgetMonthYear(C208_MONTH_FROM, C208_YEAR_FROM, C208_MONTH_TO, C208_YEAR_TO, C208_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCode(7).Text) = gConstOrgFormat Then
      mskOrgCode(7).Text = Trim$(mskOrgCode(6).Text)
   End If
         
   If mskOrgCode(C208_ORG_FROM).Text <> "___-__" Then
      If Len(txtOrgName(C208_ORG_FROM).Text) = 0 Then
         Call GetDataOrg(C208_ORG_FROM)
      End If
   End If
   If mskOrgCode(C208_ORG_TO).Text <> "___-__" Then
      If Len(txtOrgName(C208_ORG_TO).Text) = 0 Then
         Call GetDataOrg(C208_ORG_TO)
      End If
   End If
   If Not Validate_MskOrgAddress(mskOrgCode(C208_ORG_FROM), False, lblOrg(C208_ORG_FROM).Caption) Then
      GoTo BEFORE_EXIT
   End If
   If Not Validate_MskOrgAddress(mskOrgCode(C208_ORG_TO), False, lblOrg(C208_ORG_TO).Caption) Then
      GoTo BEFORE_EXIT
   End If

   ValidateEMSR208 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR208")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR208", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR209() As Boolean
On Error GoTo ErrHandle
Dim GroupCodeTemp As String

   ValidateEMSR209 = False
   'fraReport(5).Visible = True
   If Trim$(mskOrgCode(5).Text) = gConstOrgFormat Then
      mskOrgCode(5).Text = Trim$(mskOrgCode(4).Text)
   End If

   GroupCodeTemp = ""

   If Trim$(txtEqTypeCode(11).Text) = "" Then
      If Trim$(txtEqGroupCode(1).Text) <> "" Then
         GroupCodeTemp = Trim$(txtEqGroupCode(1).Text)
      End If
      txtEqTypeCode(11).Text = Trim$(txtEqTypeCode(10).Text)
   End If
   
   If Trim$(txtEqGroupCode(1).Text) = "" Then
      If GroupCodeTemp <> "" Then
         txtEqGroupCode(1).Text = GroupCodeTemp
      Else
         txtEqGroupCode(1).Text = Trim$(txtEqGroupCode(0).Text)
      End If
   End If

   If Len(txtYear(C209_YEAR_FROM).Text) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, lblYear(C209_YEAR_FROM).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(C209_YEAR_FROM).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Year(txtYear(C209_YEAR_FROM).Text) Then
            If txtYear(C209_YEAR_FROM).Enabled Then txtYear(C209_YEAR_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
   End If
   
   If Len(txtYear(C209_YEAR_TO).Text) > 0 Then
      If Not Validate_Year(txtYear(C209_YEAR_TO).Text) Then
         If txtYear(C209_YEAR_TO).Enabled Then txtYear(C209_YEAR_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(txtYear(C209_YEAR_FROM).Text) > val(txtYear(C209_YEAR_TO).Text) Then
         Call MsgBox(GetMsg(Invalid_Data, lblYear(C209_YEAR_FROM).Caption, lblYear(C209_YEAR_FROM).Caption & "ต้องไม่มากกว่า" & lblYear(C209_YEAR_TO).Caption))
         txtYear(C209_YEAR_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(txtYear(C209_YEAR_TO).Text) > 0 Then
      If val(txtYear(C209_YEAR_FROM).Text) - val(txtYear(C209_YEAR_TO).Text) > 4 Then
         Call MsgBox(GetMsg(Invalid_Data, lblYear(C209_YEAR_FROM).Caption, "สามารถสอบถามข้อมูลได้ในช่วง 5 ปี เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtYear(C209_YEAR_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If mskOrgCode(C209_ORG_FROM).Text <> "___-__" Then
      If Len(txtOrgName(C209_ORG_FROM).Text) = 0 Then
         Call GetDataOrg(C209_ORG_FROM)
      End If
   End If
   If mskOrgCode(C209_ORG_TO).Text <> "___-__" Then
      If Len(txtOrgName(C209_ORG_TO).Text) = 0 Then
         Call GetDataOrg(C209_ORG_TO)
      End If
   End If
   If Not Validate_MskOrgAddress(mskOrgCode(C209_ORG_FROM), False, lblOrg(C209_ORG_FROM).Caption) Then
      GoTo BEFORE_EXIT
   End If
   If Not Validate_MskOrgAddress(mskOrgCode(C209_ORG_TO), False, lblOrg(C209_ORG_TO).Caption) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CheckFromTo(txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).Text, txtEqTypeCode(C209_EQ_TYPE_CODE_TO).Text, "รหัสเครื่องจักรกล จาก", "รหัสเครื่องจักรกล ถึง") Then
      txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CheckFromTo(txtEqGroupCode(C209_EQ_GROUP_CODE_FROM).Text, txtEqGroupCode(C209_EQ_GROUP_CODE_TO).Text, "รหัสเครื่องจักรกล จาก", "รหัสเครื่องจักรกล ถึง") Then
      txtEqGroupCode(C209_EQ_GROUP_CODE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateEMSR209 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR209")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR209", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR210() As Boolean
On Error GoTo ErrHandle
Dim GroupCodeTemp As String

   ValidateEMSR210 = False
   'fraReport(6).Visible = True
   GroupCodeTemp = ""
   
   If Trim$(txtEqTypeCode(7).Text) = "" Then
      If Trim$(txtEqGroupCode(3).Text) <> "" Then
         GroupCodeTemp = Trim$(txtEqGroupCode(3).Text)
      End If
      txtEqTypeCode(7).Text = Trim$(txtEqTypeCode(6).Text)
   End If
   
   If Trim$(txtEqGroupCode(3).Text) = "" Then
      If GroupCodeTemp <> "" Then
         txtEqGroupCode(3).Text = GroupCodeTemp
      Else
         txtEqGroupCode(3).Text = Trim$(txtEqGroupCode(2).Text)
      End If
   End If
   
   If Len(txtYear(C210_YEAR_FROM).Text) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, lblYear(C210_YEAR_FROM).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(C210_YEAR_FROM).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Year(txtYear(C210_YEAR_FROM).Text) Then
            If txtYear(C210_YEAR_FROM).Enabled Then txtYear(C210_YEAR_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
   End If
   
   If Len(txtYear(C210_YEAR_TO).Text) > 0 Then
      If Not Validate_Year(txtYear(C210_YEAR_TO).Text) Then
         If txtYear(C210_YEAR_TO).Enabled Then txtYear(C210_YEAR_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(txtYear(C210_YEAR_FROM).Text) > val(txtYear(C210_YEAR_TO).Text) Then
         Call MsgBox(GetMsg(Invalid_Data, lblYear(C210_YEAR_FROM).Caption, lblYear(C210_YEAR_FROM).Caption & "ต้องไม่มากกว่า" & lblYear(C210_YEAR_TO).Caption))
         txtYear(C210_YEAR_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(txtYear(C210_YEAR_TO).Text) > 0 Then
      If val(txtYear(C210_YEAR_FROM).Text) - val(txtYear(C210_YEAR_TO).Text) > 4 Then
         Call MsgBox(GetMsg(Invalid_Data, lblYear(C210_YEAR_FROM).Caption, "สามารถสอบถามข้อมูลได้ในช่วง 5 ปี เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtYear(C210_YEAR_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not modUtil.CheckFromTo(txtEqTypeCode(C210_EQ_TYPE_CODE_FROM).Text, txtEqTypeCode(C210_EQ_TYPE_CODE_TO).Text, "รหัสเครื่องจักรกล จาก", "รหัสเครื่องจักรกล ถึง") Then
      txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CheckFromTo(txtEqGroupCode(C210_EQ_GROUP_CODE_FROM).Text, txtEqGroupCode(C210_EQ_GROUP_CODE_TO).Text, "รหัสเครื่องจักรกล จาก", "รหัสเครื่องจักรกล ถึง") Then
      txtEqGroupCode(C210_EQ_GROUP_CODE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateEMSR210 = True
         
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR210")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR210", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR211() As Boolean
On Error GoTo ErrHandle
Dim GroupCodeTemp As String

   ValidateEMSR211 = False
   'fraReport(11).Visible = True
   
   '========== Validate Budget Year, Month ==========
   If Len(Trim$(txtYear(C211_BUDGET_YEAR).Text)) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, lblYear(C211_BUDGET_YEAR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(C211_BUDGET_YEAR).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Year(txtYear(C211_BUDGET_YEAR).Text) Then
         If txtYear(C211_BUDGET_YEAR).Enabled Then
            txtYear(C211_BUDGET_YEAR).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Trim$(cboMonth(C211_YEAR_MONTH_FR).Text) = "" And Trim$(cboMonth(C211_YEAR_MONTH_TO).Text) <> "" Then
      Call MsgBox(GetMsg(Missing_Data, lblMonth(C211_YEAR_MONTH_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      cboMonth(C211_YEAR_MONTH_FR).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth(C211_YEAR_MONTH_FR).listindex > 0 And cboMonth(C211_YEAR_MONTH_TO).listindex > 0 Then
      Dim monthFrom As String
      Dim monthTo As String
      Call GetIndexOfCboBudgetMonth(cboMonth(C211_YEAR_MONTH_FR), monthFrom)
      Call GetIndexOfCboBudgetMonth(cboMonth(C211_YEAR_MONTH_TO), monthTo)
   
      If Not CheckFromTo(GetBudgetYearMonth(CInt(monthFrom), Trim$(txtYear(C211_BUDGET_YEAR).Text)), GetBudgetYearMonth(CInt(monthTo), Trim$(txtYear(C211_BUDGET_YEAR).Text)), lblMonth(C211_YEAR_MONTH_FR).Caption, lblMonth(C211_YEAR_MONTH_TO).Caption) Then
         Me.Enabled = True
         If cboMonth(C211_YEAR_MONTH_FR).Enabled Then
            cboMonth(C211_YEAR_MONTH_FR).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf cboMonth(C211_YEAR_MONTH_FR).listindex < 1 And cboMonth(C211_YEAR_MONTH_TO).listindex > 0 Then
      MsgBox GetMsg(Missing_Data, lblMonth(C211_YEAR_MONTH_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboMonth(C211_YEAR_MONTH_FR).Enabled Then
         cboMonth(C211_YEAR_MONTH_FR).SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf cboMonth(C211_YEAR_MONTH_FR).listindex >= 1 And cboMonth(C211_YEAR_MONTH_TO).listindex <= 0 Then
      cboMonth(C211_YEAR_MONTH_TO).listindex = cboMonth(C211_YEAR_MONTH_FR).listindex
   End If
   
   '========== Validate Org ==========
   If Trim$(mskOrgCode(52)) = gConstOrgFormat Then
      mskOrgCode(52).Text = Trim$(mskOrgCode(51).Text)
   End If
   
   If mskOrgCode(C211_ORG_CODE_FROM).Text <> "___-__" Then
      If Len(txtOrgName(C211_ORG_CODE_FROM).Text) = 0 Then
         Call GetDataOrg(C211_ORG_CODE_FROM)
      End If
   End If
   If mskOrgCode(C211_ORG_CODE_TO).Text <> "___-__" Then
      If Len(txtOrgName(C211_ORG_CODE_TO).Text) = 0 Then
         Call GetDataOrg(C211_ORG_CODE_TO)
      End If
   End If
   If mskOrgCode(C211_ORG_CODE_FROM).Text <> gConstOrgFormat Then
      If Len(txtOrgName(C211_ORG_CODE_FROM).Text) = 0 Then
         Call GetDataOrg(C211_ORG_CODE_FROM)
      End If
   End If
   If mskOrgCode(C211_ORG_CODE_TO).Text <> gConstOrgFormat Then
      If Len(txtOrgName(C211_ORG_CODE_TO).Text) = 0 Then
         Call GetDataOrg(C211_ORG_CODE_TO)
      End If
   End If
   
   If Not Validate_MskOrgAddress(mskOrgCode(C211_ORG_CODE_FROM), False, lblOrg(C211_ORG_CODE_FROM).Caption) Then
      mskOrgCode(C211_ORG_CODE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_MskOrgAddress(mskOrgCode(C211_ORG_CODE_TO), False, lblOrg(C211_ORG_CODE_TO).Caption) Then
      mskOrgCode(C211_ORG_CODE_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   '========== Validate EqTypeCode, GroupCode ==========
   GroupCodeTemp = ""
   
   If Trim$(txtEqTypeCode(52).Text) = "" Then
      If Trim$(txtEqGroupCode(51).Text) <> "" Then
         GroupCodeTemp = Trim$(txtEqGroupCode(52).Text)
      End If
      txtEqTypeCode(52).Text = Trim$(txtEqTypeCode(51).Text)
   End If
   
   If Trim$(txtEqGroupCode(52).Text) = "" Then
      If GroupCodeTemp <> "" Then
         txtEqGroupCode(52).Text = GroupCodeTemp
      Else
         txtEqGroupCode(52).Text = Trim$(txtEqGroupCode(51).Text)
      End If
   End If
   
   If (Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text) <> "") Then
      If Len(Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text)) <> 2 Then
         Call MsgBox(GetMsg(Invalid_Data, lblEqType(C211_EQ_TYPE_CODE_FR).Caption, "รหัสเครื่องจักรกลต้องมี 2 หลัก"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtEqTypeCode(C211_EQ_TYPE_CODE_FR).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If (Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_TO).Text) <> "") Then
      If Len(Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_TO).Text)) <> 2 Then
         Call MsgBox(GetMsg(Invalid_Data, lblEqType(C211_EQ_TYPE_CODE_TO).Caption, "รหัสเครื่องจักรกลต้องมี 2 หลัก"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtEqTypeCode(C211_EQ_TYPE_CODE_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text) = "" And Trim$(txtEqTypeCode(C211_EQ_TYPE_CODE_TO).Text) <> "" Then
      Call MsgBox(GetMsg(Missing_Data, lblEqType(C211_EQ_TYPE_CODE_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtEqTypeCode(C211_EQ_TYPE_CODE_FR).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_FR).Text) <> "") Then
      If Len(Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_FR).Text)) <> 2 Then
         Call MsgBox(GetMsg(Invalid_Data, lblEqGroup(C211_RENT_GROUP_CODE_FR).Caption, "รหัสกลุ่มเครื่องจักรกลต้องมี 2 หลัก"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtEqGroupCode(C211_RENT_GROUP_CODE_FR).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If (Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_TO).Text) <> "") Then
      If Len(Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_TO).Text)) <> 2 Then
         Call MsgBox(GetMsg(Invalid_Data, lblEqGroup(C211_RENT_GROUP_CODE_TO).Caption, "รหัสกลุ่มเครื่องจักรกลต้องมี 2 หลัก"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtEqGroupCode(C211_RENT_GROUP_CODE_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_FR).Text) = "" And Trim$(txtEqGroupCode(C211_RENT_GROUP_CODE_TO).Text) <> "" Then
      Call MsgBox(GetMsg(Missing_Data, lblEqGroup(C211_RENT_GROUP_CODE_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtEqGroupCode(C211_RENT_GROUP_CODE_FR).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   '========== Validate Running Number ==========
   If Trim$(txtEqNum(C211_EQ_NUM_FR).Text) = "" And Trim$(txtEqNum(C211_EQ_NUM_TO).Text) <> "" Then
      Call MsgBox(GetMsg(Missing_Data, lblEqNum(C211_EQ_NUM_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtEqNum(C211_EQ_NUM_FR).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   '========== Validate ปี ค.ศ. ที่ผลิต ==========
   If (Trim$(txtYearR211.Text) <> "") Then
      If Len(Trim$(txtYearR211.Text)) <> 4 Then
         Call MsgBox(GetMsg(Invalid_Data, lblYearR211.Caption, "ปี ค.ศ. ต้องเป็นตัวเลข 4 หลัก"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtYearR211.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateEMSR211 = True
         
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR211")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR211", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR212() As Boolean
On Error GoTo ErrHandle
      ValidateEMSR212 = False
      'fraReport(7).Visible = True
      If Trim$(mskOrgCode(3).Text) = gConstOrgFormat Then
         mskOrgCode(3).Text = Trim$(mskOrgCode(2).Text)
      End If
      
      If Not Validate_Date_MaskEd(mskDate(C212_DATE_FROM), lblDate(C212_DATE_FROM).Caption, True) Then
         mLock.UnlockUI
         mskDate(C212_DATE_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Date_MaskEd(mskDate(C212_DATE_TO), lblDate(C212_DATE_TO).Caption, False) Then
         mLock.UnlockUI
         mskDate(C212_DATE_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
      If mskDate(C212_DATE_TO).Text <> "__/__/____" Then
         If DateDMY2YMD(mskDate(C212_DATE_FROM).Text) > DateDMY2YMD(mskDate(C212_DATE_TO).Text) Then
            Call MsgBox(GetMsg(Invalid_Data, lblDate(C212_DATE_FROM).Caption, lblDate(C212_DATE_FROM).Caption & "ต้องไม่มากกว่า" & lblDate(C212_DATE_TO).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
            mskDate(C212_DATE_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      If mskOrgCode(C212_ORG_FROM).Text <> "___-__" Then
         If Len(txtOrgName(C212_ORG_FROM).Text) = 0 Then
            Call GetDataOrg(C212_ORG_FROM)
         End If
      End If
      If mskOrgCode(C212_ORG_TO).Text <> "___-__" Then
         If Len(txtOrgName(C212_ORG_TO).Text) = 0 Then
            Call GetDataOrg(C212_ORG_TO)
         End If
      End If

      If Not Validate_MskOrgAddress(mskOrgCode(C212_ORG_FROM), False, lblOrg(C212_ORG_FROM).Caption) Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_MskOrgAddress(mskOrgCode(C212_ORG_TO), False, lblOrg(C212_ORG_TO).Caption) Then
         GoTo BEFORE_EXIT
      End If
      
      ValidateEMSR212 = True
         
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR212")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR212", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR213() As Boolean
On Error GoTo ErrHandle

   ValidateEMSR213 = False
   
   'fraReport(7).Visible = True
   If Trim$(mskOrgCode(3).Text) = gConstOrgFormat Then
      mskOrgCode(3).Text = Trim$(mskOrgCode(2).Text)
   End If

   If Not Validate_Date_MaskEd(mskDate(C212_DATE_FROM), lblDate(C212_DATE_FROM).Caption, True) Then
      mLock.UnlockUI
      mskDate(C212_DATE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date_MaskEd(mskDate(C212_DATE_TO), lblDate(C212_DATE_TO).Caption, False) Then
      mLock.UnlockUI
      mskDate(C212_DATE_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   If mskDate(C212_DATE_TO).Text <> "__/__/____" Then
      If DateDMY2YMD(mskDate(C212_DATE_FROM).Text) > DateDMY2YMD(mskDate(C212_DATE_TO).Text) Then
         Call MsgBox(GetMsg(Invalid_Data, lblDate(C212_DATE_FROM).Caption, lblDate(C212_DATE_FROM).Caption & "ต้องไม่มากกว่า" & lblDate(C212_DATE_TO).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mskDate(C212_DATE_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If mskOrgCode(C212_ORG_FROM).Text <> "___-__" Then
      If Len(txtOrgName(C212_ORG_FROM).Text) = 0 Then
         Call GetDataOrg(C212_ORG_FROM)
      End If
   End If
   If mskOrgCode(C212_ORG_TO).Text <> "___-__" Then
      If Len(txtOrgName(C212_ORG_TO).Text) = 0 Then
         Call GetDataOrg(C212_ORG_TO)
      End If
   End If

   If Not Validate_MskOrgAddress(mskOrgCode(C212_ORG_FROM), False, lblOrg(C212_ORG_FROM).Caption) Then
      GoTo BEFORE_EXIT
   End If
   If Not Validate_MskOrgAddress(mskOrgCode(C212_ORG_TO), False, lblOrg(C212_ORG_TO).Caption) Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateEMSR213 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR213")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR213", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR214() As Boolean
On Error GoTo ErrHandle
Dim GroupCodeTemp As String

   ValidateEMSR214 = False
   'fraReport(9).Visible = True
   
   '========== Validate Budget Year, Month ==========
   If Len(Trim$(txtYear(C214_YEAR).Text)) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, lblYear(C214_YEAR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(C214_YEAR).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Year(txtYear(C214_YEAR).Text) Then
         If txtYear(C214_YEAR).Enabled Then txtYear(C214_YEAR).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If cboMonth(C214_MONTH_FROM).listindex > 0 And cboMonth(C214_MONTH_TO).listindex > 0 Then
      Dim monthFrom As String
      Dim monthTo As String
      Call GetIndexOfCboBudgetMonth(cboMonth(C214_MONTH_FROM), monthFrom)
      Call GetIndexOfCboBudgetMonth(cboMonth(C214_MONTH_TO), monthTo)
   
      If Not CheckFromTo(GetBudgetYearMonth(CInt(monthFrom), Trim$(txtYear(C214_YEAR).Text)), GetBudgetYearMonth(CInt(monthTo), Trim$(txtYear(C214_YEAR).Text)), lblMonth(C214_MONTH_FROM).Caption, lblMonth(C214_MONTH_TO).Caption) Then
         Me.Enabled = True
         If cboMonth(C214_MONTH_FROM).Enabled Then
            cboMonth(C214_MONTH_FROM).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf cboMonth(C214_MONTH_FROM).listindex < 1 And cboMonth(C214_MONTH_TO).listindex > 0 Then
      MsgBox GetMsg(Missing_Data, lblMonth(C214_MONTH_FROM).Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboMonth(C214_MONTH_FROM).Enabled Then
         cboMonth(C214_MONTH_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf cboMonth(C214_MONTH_FROM).listindex >= 1 And cboMonth(C214_MONTH_TO).listindex <= 0 Then
      cboMonth(C214_MONTH_TO).listindex = cboMonth(C214_MONTH_FROM).listindex
   End If
   
   '========== Validate Org ==========
   If Trim$(mskOrgCode(9)) = gConstOrgFormat Then
      mskOrgCode(9).Text = Trim$(mskOrgCode(8).Text)
   End If
      If mskOrgCode(C214_ORG_FROM).Text <> "___-__" Then
      If Len(txtOrgName(C214_ORG_FROM).Text) = 0 Then
         Call GetDataOrg(C214_ORG_FROM)
      End If
   End If
   If mskOrgCode(C214_ORG_TO).Text <> "___-__" Then
      If Len(txtOrgName(C214_ORG_TO).Text) = 0 Then
         Call GetDataOrg(C214_ORG_TO)
      End If
   End If
   
   If Not Validate_Org(mskOrgCode(C214_ORG_FROM), False, lblOrg(C214_ORG_FROM)) Then
      Me.Enabled = True
      If mskOrgCode(C214_ORG_FROM).Enabled Then
         mskOrgCode(C214_ORG_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Org(mskOrgCode(C214_ORG_TO), False, lblOrg(C214_ORG_TO)) Then
      Me.Enabled = True
      If mskOrgCode(C214_ORG_TO).Enabled Then
         mskOrgCode(C214_ORG_TO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not CheckOrgFromTo(mskOrgCode(C214_ORG_FROM).Text, mskOrgCode(C214_ORG_TO).Text, lblOrg(C214_ORG_FROM).Caption, lblOrg(C214_ORG_TO).Caption) Then
      Me.Enabled = True
      If mskOrgCode(C214_ORG_FROM).Enabled Then
         mskOrgCode(C214_ORG_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskOrgCode(C214_ORG_FROM).Text <> gConstOrgFormat Then
      If GetLenght(txtOrgName(C214_ORG_FROM).Text) = 0 Then
         If Not GetDataOrg(C214_ORG_FROM) Then
            mskOrgCode(C214_ORG_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mskOrgCode(C214_ORG_TO).Text <> gConstOrgFormat Then
      If GetLenght(txtOrgName(C214_ORG_TO).Text) = 0 Then
         If Not GetDataOrg(C214_ORG_TO) Then
            mskOrgCode(C214_ORG_TO).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   '========== Validate EqTypeCode, GroupCode ==========
   GroupCodeTemp = ""
   
   If Trim$(txtEqTypeCode(18).Text) = "" Then
      If Trim$(txtEqGroupCode(7).Text) <> "" Then
         GroupCodeTemp = Trim$(txtEqGroupCode(7).Text)
      End If
      txtEqTypeCode(18).Text = Trim$(txtEqTypeCode(17).Text)
   End If
   
   If Trim$(txtEqGroupCode(7).Text) = "" Then
      If GroupCodeTemp <> "" Then
         txtEqGroupCode(7).Text = GroupCodeTemp
      Else
         txtEqGroupCode(7).Text = Trim$(txtEqGroupCode(6).Text)
      End If
   End If
   
   If Not CheckFromTo(txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text, txtEqTypeCode(C214_EQ_TYPE_CODE_TO).Text, lblEqType(C214_EQ_TYPE_CODE_FROM).Caption, lblEqType(C214_EQ_GROUP_CODE_TO).Caption) Then
      Me.Enabled = True
      If txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Enabled Then
         txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text) > 0 Then
      If Len(txtEqTypeName(C214_EQ_TYPE_CODE_FROM).Text) = 0 Then
         If Not GetEquipType(C214_EQ_TYPE_CODE_FROM) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If GetLenght(txtEqTypeCode(C214_EQ_TYPE_CODE_TO).Text) > 0 Then
      If Len(txtEqTypeName(C214_EQ_TYPE_CODE_TO).Text) = 0 Then
         If Not GetEquipType(C214_EQ_TYPE_CODE_TO) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not CheckFromTo(txtEqGroupCode(C214_EQ_GROUP_CODE_FROM).Text, txtEqGroupCode(C214_EQ_GROUP_CODE_TO).Text, lblEqGroup(C214_EQ_GROUP_CODE_FROM).Caption, lblEqGroup(C214_EQ_GROUP_CODE_TO).Caption) Then
      Me.Enabled = True
      If txtEqGroupCode(C214_EQ_GROUP_CODE_FROM).Enabled Then
         txtEqGroupCode(C214_EQ_GROUP_CODE_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtEqGroupCode(C214_EQ_GROUP_CODE_FROM).Text) <> "") Then
      If Not GetEqRentGroup(C214_EQ_GROUP_CODE_FROM, txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text) Then
         txtEqGroupCode(C214_EQ_GROUP_CODE_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If (Trim$(txtEqGroupCode(C214_EQ_GROUP_CODE_TO).Text) <> "") Then
      If Not GetEqRentGroup(C214_EQ_GROUP_CODE_TO, txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text) Then
         txtEqGroupCode(C214_EQ_GROUP_CODE_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '========== Validate Running Number ==========
   If Not CheckFromTo(txtEqNum(C214_EQ_NUM_FROM).Text, txtEqNum(C214_EQ_NUM_TO).Text, lblEqNum(C214_EQ_NUM_FROM).Caption, lblEqNum(C214_EQ_NUM_TO).Caption) Then
      Me.Enabled = True
      If txtEqNum(C214_EQ_NUM_FROM).Enabled Then
         txtEqNum(C214_EQ_NUM_FROM).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
      '========== Validate DOH No ==========
   If Not Validate_Machine(mskDohNo(C214_DOH_NO).Text, False, lblDohNo(C214_DOH_NO).Caption) Then
      Me.Enabled = True
      If mskDohNo(C214_DOH_NO).Enabled Then
         mskDohNo(C214_DOH_NO).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optServiceOption(0).value = False And optServiceOption(1).value = False Then
      MsgBox GetMsg(Reguire_OptionButton, "รูปแบบการแสดงรายงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If optServiceOption(0).Enabled Then
         optServiceOption(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   ValidateEMSR214 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR214")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR214", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR215() As Boolean
On Error GoTo ErrHandle
   ValidateEMSR215 = False
   'fraReport(15).Visible = True
   
   If Not ValidateBudgetMonthYear(C215_MONTH_FR, C215_YEAR_FR, C215_MONTH_TO, C215_YEAR_TO, C215_BUDGET_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCode(54).Text) = gConstOrgFormat Then
      mskOrgCode(54).Text = Trim$(mskOrgCode(53).Text)
   End If
   
   If mskOrgCode(C215_ORG_CODE_FR).Text <> "___-__" Then
      If Len(txtOrgName(C215_ORG_CODE_FR).Text) = 0 Then
         Call GetDataOrg(C215_ORG_CODE_FR)
      End If
   End If
   If mskOrgCode(C215_ORG_CODE_TO).Text <> "___-__" Then
      If Len(txtOrgName(C215_ORG_CODE_TO).Text) = 0 Then
         Call GetDataOrg(C215_ORG_CODE_TO)
      End If
   End If
   
   If mskOrgCode(C215_ORG_CODE_FR).Text = gConstOrgFormat Then
      Call MsgBox(GetMsg(Missing_Data, lblOrg(C215_ORG_CODE_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mskOrgCode(C215_ORG_CODE_FR).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Len(txtOrgName(C215_ORG_CODE_FR).Text) = 0 Then
         Call GetDataOrg(C215_ORG_CODE_FR)
      End If
   End If
   If Not Validate_MskOrgAddress(mskOrgCode(C215_ORG_CODE_TO), False, lblOrg(C215_ORG_CODE_TO).Caption) Then
      mskOrgCode(C215_ORG_CODE_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If rdbOrderBy(C215_ORDER_BY_RENTER).value = checked Then
      If Trim$(cboRenterType(C215_RENTER_TYPE).Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblRenterType(C215_RENTER_TYPE).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         cboRenterType(C215_RENTER_TYPE).SetFocus
         GoTo BEFORE_EXIT
      End If
      If Trim$(txtRenterName(C215_RENTER_NAME).Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblRenterName(C215_RENTER_NAME).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtRenterName(C215_RENTER_NAME).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateEMSR215 = True
         
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR215")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR215", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR216() As Boolean
On Error GoTo ErrHandle
    ValidateEMSR216 = False
   'fraReport(15).Visible = True
   
   If Not ValidateBudgetMonthYear(C215_MONTH_FR, C215_YEAR_FR, C215_MONTH_TO, C215_YEAR_TO, C215_BUDGET_YEAR) Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCode(54).Text) = gConstOrgFormat Then
      mskOrgCode(54).Text = Trim$(mskOrgCode(53).Text)
   End If
   
   If mskOrgCode(C215_ORG_CODE_FR).Text <> "___-__" Then
      If Len(txtOrgName(C215_ORG_CODE_FR).Text) = 0 Then
         Call GetDataOrg(C215_ORG_CODE_FR)
      End If
   End If
   If mskOrgCode(C215_ORG_CODE_TO).Text <> "___-__" Then
      If Len(txtOrgName(C215_ORG_CODE_TO).Text) = 0 Then
         Call GetDataOrg(C215_ORG_CODE_TO)
      End If
   End If

   If mskOrgCode(C215_ORG_CODE_FR).Text = gConstOrgFormat Then
      Call MsgBox(GetMsg(Missing_Data, lblOrg(C215_ORG_CODE_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mskOrgCode(C215_ORG_CODE_FR).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Len(txtOrgName(C215_ORG_CODE_FR).Text) = 0 Then
         Call GetDataOrg(C215_ORG_CODE_FR)
      End If
   End If
   If Not Validate_MskOrgAddress(mskOrgCode(C215_ORG_CODE_TO), False, lblOrg(C215_ORG_CODE_TO).Caption) Then
      mskOrgCode(C215_ORG_CODE_TO).SetFocus
      GoTo BEFORE_EXIT
   End If

   If rdbOrderBy(C215_ORDER_BY_RENTER).value = checked Then
      If Trim$(cboRenterType(C215_RENTER_TYPE).Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblRenterType(C215_RENTER_TYPE).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         cboRenterType(C215_RENTER_TYPE).SetFocus
         GoTo BEFORE_EXIT
      End If
      If Trim$(txtRenterName(C215_RENTER_NAME).Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblRenterName(C215_RENTER_NAME).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtRenterName(C215_RENTER_NAME).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

    ValidateEMSR216 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR216")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR216", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR217() As Boolean
On Error GoTo ErrHandle
Dim pFormatMachine As String

   ValidateEMSR217 = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      pFormatMachine = gConstMachineFormat9
   Else
      pFormatMachine = gConstMachineFormat8
   End If

   'fraReport(12).Visible = True
   If Trim$(mskOrgCode(15).Text) = gConstOrgFormat Then
      mskOrgCode(15).Text = Trim$(mskOrgCode(14).Text)
   End If

   If Not Validate_Date(mskDate(C217_CON_DATE_FROM).Text, True, , lblDate(C217_CON_DATE_FROM).Caption, True, False) Then
      mLock.UnlockUI
      mskDate(C217_CON_DATE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(C217_CON_DATE_TO).Text, False, , lblDate(C217_CON_DATE_TO).Caption, True, False) Then
      mLock.UnlockUI
      mskDate(C217_CON_DATE_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   If mskDate(C217_CON_DATE_TO).Text <> gConstMskDate Then
      If DateDMY2YMD(mskDate(C217_CON_DATE_FROM).Text) > DateDMY2YMD(mskDate(C217_CON_DATE_TO).Text) Then
         Call MsgBox(GetMsg(Invalid_Data, lblDate(C217_CON_DATE_FROM).Caption, lblDate(C217_CON_DATE_FROM).Caption & "ต้องไม่มากกว่า" & lblDate(C217_CON_DATE_TO).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mskDate(C217_CON_DATE_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskOrgCode(C217_RENT_ORG_FROM).Text <> gConstOrgFormat Then
      If Len(txtOrgName(C217_RENT_ORG_FROM).Text) = 0 Then
         If Not GetDataOrg(C217_RENT_ORG_FROM, True) Then
            mLock.UnlockUI
            mskOrgCode(C217_RENT_ORG_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mskOrgCode(C217_RENT_ORG_TO).Text <> gConstOrgFormat Then
      If Len(txtOrgName(C217_RENT_ORG_TO).Text) = 0 Then
         If Not GetDataOrg(C217_RENT_ORG_TO, True) Then
            mLock.UnlockUI
            mskOrgCode(C217_RENT_ORG_TO).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not Validate_MskOrgAddress(mskOrgCode(C217_RENT_ORG_FROM), False, lblOrg(C217_RENT_ORG_FROM).Caption) Then
      mskOrgCode(C217_RENT_ORG_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskOrgAddress(mskOrgCode(C217_RENT_ORG_TO), False, lblOrg(C217_RENT_ORG_TO).Caption) Then
      mskOrgCode(C217_RENT_ORG_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckOrgFromTo(mskOrgCode(C217_RENT_ORG_FROM).Text, mskOrgCode(C217_RENT_ORG_TO).Text, _
                         lblOrg(C217_RENT_ORG_FROM).Caption, lblOrg(C217_RENT_ORG_TO).Caption) Then
      mskOrgCode(C217_RENT_ORG_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDohNo(C217_DOH_ID).Text) <> pFormatMachine Then
      If Not GetDataDohId(C217_DOH_ID, "") Then
         mskDohNo(C217_DOH_ID).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateEMSR217 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR217")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR217", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR218() As Boolean
On Error GoTo ErrHandle

   ValidateEMSR218 = False
   
   'fraReport(13).Visible = True
   
   If Not Validate_Date(mskDate(C218_SEND_DATE_FR).Text, True, , lblDate(C218_SEND_DATE_FR).Caption, True, False) Then
      mLock.UnlockUI
      mskDate(C218_SEND_DATE_FR).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(C218_SEND_DATE_TO).Text, True, , lblDate(C218_SEND_DATE_TO).Caption, True, False) Then
      mLock.UnlockUI
      mskDate(C218_SEND_DATE_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   If mskDate(C218_SEND_DATE_TO).Text <> gConstMskDate Then
      If DateDMY2YMD(mskDate(C218_SEND_DATE_FR).Text) > DateDMY2YMD(mskDate(C218_SEND_DATE_TO).Text) Then
         Call MsgBox(GetMsg(Invalid_Data, lblDate(C218_SEND_DATE_FR).Caption, lblDate(C218_SEND_DATE_FR).Caption & "ต้องไม่มากกว่า" & lblDate(C218_SEND_DATE_TO).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mskDate(C218_SEND_DATE_FR).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskOrgCode(C218_RENT_ORG_ID).Text = gConstOrgFormat Then
      Call MsgBox(GetMsg(Missing_Data, lblOrg(C218_RENT_ORG_ID).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      If Len(txtOrgName(C218_RENT_ORG_ID).Text) = 0 Then
         If Not GetDataOrg(C218_RENT_ORG_ID, True) Then
            mLock.UnlockUI
            mskOrgCode(C218_RENT_ORG_ID).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not Validate_MskOrgAddress(mskOrgCode(C218_RENT_ORG_ID), True, lblOrg(C218_RENT_ORG_ID).Caption) Then
      mskOrgCode(C218_RENT_ORG_ID).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateEMSR218 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR218")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR218", gErrhandler.LastErrMsg
End Function

Private Function ValidateEMSR219() As Boolean
On Error GoTo ErrHandle

    ValidateEMSR219 = False
   'fraReport(15).Visible = True
   
    If Not ValidateBudgetMonthYear(C215_MONTH_FR, C215_YEAR_FR, C215_MONTH_TO, C215_YEAR_TO, C215_BUDGET_YEAR) Then
       GoTo BEFORE_EXIT
    End If
    
    If Trim$(mskOrgCode(C215_ORG_CODE_TO).Text) = gConstOrgFormat Then 'Default OrgCodeTo if it's null
       mskOrgCode(C215_ORG_CODE_TO).Text = Trim$(mskOrgCode(C215_ORG_CODE_FR).Text)
    End If

    If mskOrgCode(C215_ORG_CODE_FR).Text <> "___-__" Then
       If Len(txtOrgName(C215_ORG_CODE_FR).Text) = 0 Then
          Call GetDataOrg(C215_ORG_CODE_FR)
       End If
    End If
    If mskOrgCode(C215_ORG_CODE_TO).Text <> "___-__" Then
       If Len(txtOrgName(C215_ORG_CODE_TO).Text) = 0 Then
          Call GetDataOrg(C215_ORG_CODE_TO)
       End If
    End If

    If mskOrgCode(C215_ORG_CODE_FR).Text = gConstOrgFormat Then
       Call MsgBox(GetMsg(Missing_Data, lblOrg(C215_ORG_CODE_FR).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
       mskOrgCode(C215_ORG_CODE_FR).SetFocus
       GoTo BEFORE_EXIT
    Else
       If Len(txtOrgName(C215_ORG_CODE_FR).Text) = 0 Then
          Call GetDataOrg(C215_ORG_CODE_FR)
       End If
    End If
    If Not Validate_MskOrgAddress(mskOrgCode(C215_ORG_CODE_TO), False, lblOrg(C215_ORG_CODE_TO).Caption) Then
       mskOrgCode(C215_ORG_CODE_TO).SetFocus
       GoTo BEFORE_EXIT
    End If

    If rdbOrderBy(C215_ORDER_BY_RENTER).value = checked Then
       If Trim$(cboRenterType(C215_RENTER_TYPE).Text) = "" Then
          Call MsgBox(GetMsg(Missing_Data, lblRenterType(C215_RENTER_TYPE).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
          cboRenterType(C215_RENTER_TYPE).SetFocus
          GoTo BEFORE_EXIT
       End If
       If Trim$(txtRenterName(C215_RENTER_NAME).Text) = "" Then
          Call MsgBox(GetMsg(Missing_Data, lblRenterName(C215_RENTER_NAME).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
          txtRenterName(C215_RENTER_NAME).SetFocus
          GoTo BEFORE_EXIT
       End If
    End If
    
    ValidateEMSR219 = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEMSR219")
   Err.Raise gErrhandler.LastErrNo, "ValidateEMSR219", gErrhandler.LastErrMsg
End Function

Private Sub cboRenterType_Click(Index As Integer)
On Error GoTo ErrHandle
      
   txtRenterCode.Text = ""
   txtRenterName(C215_RENTER_NAME).Text = ""
'   If GetRenterTypeCode(cboRenterType(C215_RENTER_TYPE)) = "" Then
'      txtRenterCode.Enabled = False
'      txtRenterName(C215_RENTER_NAME).Enabled = False
'      cmdRenterCode.Enabled = False
'   Else
'      txtRenterCode.Enabled = True
'      txtRenterName(C215_RENTER_NAME).Enabled = True
'      cmdRenterCode.Enabled = True
'   End If
   
BEFORE_EXIT:
   On Error Resume Next
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If chkToFile.value = 1 Then
   cmdToFile.Enabled = True
   If Not treeReport.SelectedItem Is Nothing Then
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & mCurrent_Key_Report & ".csv"
   End If
Else
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   txtToFile.Text = ""
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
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



Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
    Unload Me
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqGroup_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmEMSS228
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbDefault
   Set frm = New frmEMSS228
   
   If mCurrent_Key_Report = "EMSR201" Then
      frm.EQ_TYPE_CODE = txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).Text
   ElseIf mCurrent_Key_Report = "EMSR206" Then
      frm.EQ_TYPE_CODE = txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).Text
   ElseIf mCurrent_Key_Report = "EMSR207" Then
      frm.EQ_TYPE_CODE = txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).Text
   ElseIf mCurrent_Key_Report = "EMSR209" Then
      frm.EQ_TYPE_CODE = txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).Text
   ElseIf mCurrent_Key_Report = "EMSR210" Then
      frm.EQ_TYPE_CODE = txtEqTypeCode(C210_EQ_TYPE_CODE_FROM).Text
   ElseIf mCurrent_Key_Report = "EMSR211" Then
      frm.EQ_TYPE_CODE = txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text
   ElseIf mCurrent_Key_Report = "EMSR214" Then
      frm.EQ_TYPE_CODE = txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text
   End If
   
   frm.show vbModal
   If Not frm.SelectCancel Then
      txtEqGroupCode(Index).Text = frm.RENT_GROUP_CODE
      txtEqGroupName(Index).Text = frm.RENT_GROUP_NAME
   End If
   
   Unload frm
   Set frm = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqType_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbDefault
   Set frm = New frmEMSS129
   frm.show vbModal
   If Not frm.SelectCancel Then
      txtEqTypeCode(Index).Text = frm.gId
      txtEqTypeName(Index).Text = frm.gDesc
   End If
   If mCurrent_Key_Report = "EMSR201" Then
       Call ShowEqGroup(txtEqTypeCode(C201_EQ_TYPE_CODE_FROM), txtEqTypeCode(C201_EQ_TYPE_CODE_TO), txtEqGroupCode(C201_EQ_GROUP_CODE_FROM), txtEqGroupCode(C201_EQ_GROUP_CODE_TO), cmdEqGroup(C201_EQ_GROUP_CODE_FROM), cmdEqGroup(C201_EQ_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR206" Or mCurrent_Key_Report = "EMSR207" Then
      Call ShowEqGroup(txtEqTypeCode(C206_EQ_TYPE_CODE_FROM), txtEqTypeCode(C206_EQ_TYPE_CODE_TO), txtEqGroupCode(C206_RENT_GROUP_CODE_FR), txtEqGroupCode(C206_RENT_GROUP_CODE_TO), cmdEqGroup(C206_RENT_GROUP_CODE_FR), cmdEqGroup(C206_RENT_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR209" Then
      Call ShowEqGroup(txtEqTypeCode(C209_EQ_TYPE_CODE_FROM), txtEqTypeCode(C209_EQ_TYPE_CODE_TO), txtEqGroupCode(C209_EQ_GROUP_CODE_FROM), txtEqGroupCode(C209_EQ_GROUP_CODE_TO), cmdEqGroup(C209_EQ_GROUP_CODE_FROM), cmdEqGroup(C209_EQ_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR210" Then
      Call ShowEqGroup(txtEqTypeCode(C210_EQ_TYPE_CODE_FROM), txtEqTypeCode(C210_EQ_TYPE_CODE_TO), txtEqGroupCode(C210_EQ_GROUP_CODE_FROM), txtEqGroupCode(C210_EQ_GROUP_CODE_TO), cmdEqGroup(C210_EQ_GROUP_CODE_FROM), cmdEqGroup(C210_EQ_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR211" Then
       Call ShowEqGroup(txtEqTypeCode(C211_EQ_TYPE_CODE_FR), txtEqTypeCode(C211_EQ_TYPE_CODE_TO), txtEqGroupCode(C211_RENT_GROUP_CODE_FR), txtEqGroupCode(C211_RENT_GROUP_CODE_TO), cmdEqGroup(C211_RENT_GROUP_CODE_FR), cmdEqGroup(C211_RENT_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR214" Then
       Call ShowEqGroup(txtEqTypeCode(C214_EQ_TYPE_CODE_FROM), txtEqTypeCode(C214_EQ_TYPE_CODE_TO), txtEqGroupCode(C214_EQ_GROUP_CODE_FROM), txtEqGroupCode(C214_EQ_GROUP_CODE_TO), cmdEqGroup(C214_EQ_GROUP_CODE_FROM), cmdEqGroup(C214_EQ_GROUP_CODE_TO))
   End If
   Unload frm
   Set frm = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmEMSS229
Dim sData As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS229

   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   Load frm
   frm.show vbModal

   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrgCode(Index).Text = Format_Org(sData)
      txtOrgName(Index).Text = frm.gORG_NAME
      mskOrgCode(Index).tag = frm.gORG_ID
   End If
   mLock.UnlockUI
   If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus
   Unload frm

'   Frm.gService_Type = "D"
'   Frm.gAmphur_Level = "N"
'   Frm.gStatus = "Y"
'
'   Load Frm
'   Frm.Show vbModal
'
'   If Not Frm.SelectCancel Then
'      sData = Frm.gORG_CODE & Frm.gORG_SUBCODE
'      mskOrgCode(Index).Text = Format_Org(sData)
'      txtOrgName(Index).Text = Frm.gORG_NAME
'      mskOrgCode(Index).Tag = Frm.gORG_ID
'   End If
'
'   mLock.UnlockUI
'   If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus
'   Unload Frm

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

Private Function GetDataOrg(Index As Long, Optional ByVal pReport202 As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim sOrg_name As String
   Dim sOrg_ID As String
   Dim sSERVICE_OPTION As String
      GetDataOrg = False
   If Not Validate_Org(mskOrgCode(Index), , lblOrg(Index).Caption) Then mLock.UnlockUI: If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
      sSERVICE_OPTION = "I"
      If Not LoadDataOrg(mskOrgCode(Index), lblOrg(Index).Caption, sOrg_name, sOrg_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrgName(Index).Text = sOrg_name
      mskOrgCode(Index).tag = sOrg_ID
      GetDataOrg = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataOrg")
   Err.Raise gErrhandler.LastErrNo, "GetDataOrg", gErrhandler.LastErrMsg
End Function

Private Sub cmdPreview_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   'Debug.Print "cmdPreview_Click", treeReport.SelectedItem.Text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Not validate_data_preview Then
      GoTo BEFORE_EXIT
   End If
   If chkToFile.value And txtToFile.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " Part File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   flagPrint = False
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
         
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPreview_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdPrint_Click()
  If Not mLock.lockUI Then
      Exit Sub
   End If

   'Debug.Print "cmdPrint_Click", treeReport.SelectedItem.Text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Not validate_data_preview Then
      GoTo BEFORE_EXIT
   End If
   If chkToFile.value And txtToFile.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " Part File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   flagPrint = True
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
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

Private Sub cmdRenterCode_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS275
Dim sData As String

   If Not mLock.lockUI Then
      Exit Sub
   End If
   Me.Enabled = False
   Set frm = New frmEMSS275
   
   frm.LOCK_CBO = True
   frm.RENTER_TYPE = GetRenterTypeCode(cboRenterType(C215_RENTER_TYPE))
   If mCurrent_Key_Report = "EMSR219" Then
      frm.notShowAllOrg = True
   End If
   Load frm
   frm.show vbModal
   If Not frm.Cancel Then
      Call SetCboRenterType(frm.RENTER_TYPE)
      txtRenterCode.Text = frm.RENTER_CODE
      txtRenterName(C215_RENTER_NAME).Text = Trim$(frm.RENTER_TITLE_NAME & frm.RENTER_FIRST_NAME & "  " & frm.RENTER_LAST_NAME)
   End If
   mLock.UnlockUI
'   If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Me.Enabled = True
   Exit Sub
ErrHandle:
   Me.Enabled = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectFileDialog(CmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle

   CmdDialog.filename = ""
   CmdDialog.DialogTitle = "ระบุชื่อ File"
   CmdDialog.InitDir = gAppPathReport
   CmdDialog.Flags = cdlOFNOverwritePrompt
   CmdDialog.Filter = FilterPic
   CmdDialog.FilterIndex = 1
   CmdDialog.ShowSave
   txtToFile.Text = CmdDialog.filename

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub



Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = mSCREEN_NO 'SCREEN_ID '
      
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

   Dim cmd As CommandButton
   Dim cbo As ComboBox
   
   Set mLock = New clsLockUI
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType

   Call InitForm_Style(Me)
   CmdPreview.Enabled = False
   FlagSelectRpt = False
   cmdPrint.Enabled = False
   
   fraFile.Enabled = False
   txtToFile.Locked = True
   For Each cmd In Me.cmdDate
      cmd.Picture = LoadResPicture("CALENDAR", vbResBitmap)
   Next cmd
   
   For Each cmd In Me.cmdEqGroup
      cmd.Enabled = False
   Next cmd
   
   For Each cbo In Me.cboMonth
      Call AddTaxDate(cbo.Index)
'      Call LoadComboBudgetMonth(cbo)
   Next cbo
   
   If Trim(gSelectBudget) = "" Then
      Call LoadReport_Private
   Else
      Call LoadReport
   End If
   Call LoadPermissionToTree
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

Private Sub SetHide_fram()
Dim fra As Frame
    
   'ซ่อน
   For Each fra In frmEMSS225.fraReport
      fra.Width = 5350
      fra.top = 1100
      fra.Left = 6180
      fra.Visible = False
      fra.BackColor = &HC0FFFF
      fra.Caption = ""
   Next
   
   fraReport(0).Height = 4400
   fraReport(1).Height = 3945
   fraReport(2).Height = 3885
   fraReport(3).Height = 2385
   fraReport(4).Height = 3135
   fraReport(5).Height = 3135
   fraReport(6).Height = 2505
   fraReport(7).Height = 1815
   fraReport(8).Height = 1665
   fraReport(9).Height = 5485
   fraReport(10).Height = 2460
   fraReport(11).Height = 4935
   fraReport(12).Height = 2355
   fraReport(13).Height = 2145
   fraReport(15).Height = 4455
   
End Sub

Private Sub LoadReport_Private()
Dim i As Integer

   Call SetHide_fram ' ซ่อน fram
   fraCondition.Visible = False
   With treeReport
      i = 0
      treeReport.Nodes.Clear
      treeReport.Nodes.Add , tvwFirst, "EMSS225", TITLE_NAME
      '12***
      .Nodes.Add "EMSS225", tvwChild, "EMSR212", (i + 1) & ".รายงานการเช่าเครื่องจักรกลเอกชน"
      i = i + 1
         
      '13***
      .Nodes.Add "EMSS225", tvwChild, "EMSR213", (i + 1) & ".รายงานสรุปการเช่าเครื่องจักรกลเอกชน"
      i = i + 1
      
      Call SetTreePermission(mSCREEN_NO, treeReport, gCurrBudgetEquipType)
      treeReport.Nodes(1).Expanded = True 'แสดงทั้งหมด ของ Tree
      
   End With

End Sub

Private Sub LoadReport()
Dim i As Long
   
   Call SetHide_fram ' ซ่อน fram
   fraCondition.Visible = False
   
   i = 0
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "EMSS225", TITLE_NAME
   
   With treeReport
   

         '1****
         .Nodes.Add "EMSS225", tvwChild, "EMSR201", (i + 1) & ".รายงานการปฏิบัติงานของเครื่องจักร-ยานพาหนะ"
         i = i + 1
         
         '2****
         .Nodes.Add "EMSS225", tvwChild, "EMSR202", (i + 1) & ".รายงานสรุปยอดค่าเช่าเครื่องจักรกล (ส่งฝ่ายบัญชี)"
         i = i + 1
         
         '3****
         .Nodes.Add "EMSS225", tvwChild, "EMSR203", (i + 1) & ".รายงาน Utilization ของเครื่องจักรกลตามรหัสเครื่องจักรกล + ศูนย์เครื่องจักรกล"
         i = i + 1
         
         '4****
         .Nodes.Add "EMSS225", tvwChild, "EMSR204", (i + 1) & ".รายงาน Utilization ของเครื่องจักรกลตามรหัส-กลุ่มเครื่องจักรกล"
         i = i + 1
         
         
         '5****
         .Nodes.Add "EMSS225", tvwChild, "EMSR205", (i + 1) & ".รายงาน Utilization ของเครื่องจักรกล ตามศูนย์เครื่องจักรกล + รหัส-กลุ่มเครื่องจักรกล"
         i = i + 1
         
         
         '6****
         .Nodes.Add "EMSS225", tvwChild, "EMSR206", (i + 1) & ".รายงาน Utilization ของเครื่องจักรกล ตามรหัส-กลุ่มเครื่องจักรกล + ศูนย์เครื่องจักรกล"
         i = i + 1
         
         '7****
         .Nodes.Add "EMSS225", tvwChild, "EMSR207", (i + 1) & ".รายงานสรุป Utilization ของเครื่องจักรกล ตามรหัส-กลุ่มเครื่องจักรกล + ศูนย์เครื่องจักรกล"
         i = i + 1
         
         '8****
         .Nodes.Add "EMSS225", tvwChild, "EMSR208", (i + 1) & ".รายงานสรุป Utilization ของเครื่องจักรกล ตามศูนย์เครื่องจักรกล + รหัส-กลุ่มเครื่องจักรกล"
         i = i + 1

         '9***
         .Nodes.Add "EMSS225", tvwChild, "EMSR209", (i + 1) & ".รายงานเปรียบเทียบ Utilization ของเครื่องจักรกล ตามศูนย์เครื่องจักรกล"
         i = i + 1
         
         '10***
         .Nodes.Add "EMSS225", tvwChild, "EMSR210", (i + 1) & ".รายงานเปรียบเทียบ Utilization ของเครื่องจักรกล ตามกลุ่มเครื่องจักรกล"
         i = i + 1

         '11***
         .Nodes.Add "EMSS225", tvwChild, "EMSR211", (i + 1) & ".รายงานการใช้น้ำมันเชื้อเพลิงประจำเดือน"
         i = i + 1
      
        '12***
         .Nodes.Add "EMSS225", tvwChild, "EMSR214", (i + 1) & ".รายงานสรุปค่าเช่าเครื่องจักรกล (ส่งฝ่ายบัญชี)"
         i = i + 1
         
         '13***
         '.Nodes.Add "EMSS225", tvwChild, "EMSR215", (i + 1) & ".รายงานค่าเช่าเครื่องจักรกล แยกตามเครื่องจักรกล (ส่งฝ่ายบัญชี)"
         .Nodes.Add "EMSS225", tvwChild, "EMSR215", (i + 1) & ".รายงานค่าเช่าเครื่องจักรกลประจำเดือน (ส่งฝ่ายบัญชี)"
         i = i + 1
          
         '14***
         .Nodes.Add "EMSS225", tvwChild, "EMSR219", (i + 1) & ".รายงานค่าเช่าเครื่องจักรกล ผู้เช่านอกกรมทางหลวง (สัญญาเพิ่มเติม)"
         i = i + 1
      
        '15***
         .Nodes.Add "EMSS225", tvwChild, "EMSR216", (i + 1) & ".รายงานค่าเช่าเครื่องจักรกลที่ยืมมาให้เช่า แยกตามเครื่องจักรกล (ส่งฝ่ายบัญชี)"
         i = i + 1
      
         '16***
         .Nodes.Add "EMSS225", tvwChild, "EMSR217", (i + 1) & ".รายงานประวัติการเช่าที่มีการโอนย้ายเครื่องจักรกล"
         i = i + 1
      
         '17***
         .Nodes.Add "EMSS225", tvwChild, "EMSR218", (i + 1) & ".รายงานค่าเช่าที่ส่งฝ่ายบัญชี"
         i = i + 1

   End With
   Call SetTreePermission(mSCREEN_NO, treeReport, gCurrBudgetEquipType)
   treeReport.Nodes(1).Expanded = True 'แสดงทั้งหมด ของ Tree
   
End Sub

Private Sub LoadCboDataType()
On Error GoTo ErrHandle

   Select Case mCurrent_Key_Report
      Case "EMSR202"
         cboDataTypeR202.Clear
         cboDataTypeR202.AddItem ("แสดงข้อมูลการเช่า")
         cboDataTypeR202.AddItem ("แสดงข้อมูลการใช้")
         cboDataTypeR202.AddItem ("ทั้งหมด")
         cboDataTypeR202.listindex = 0
      Case "EMSR214"
         cboDataTypeR214.Clear
         cboDataTypeR214.AddItem ("แสดงข้อมูลการเช่า")
         cboDataTypeR214.AddItem ("แสดงข้อมูลการใช้")
         cboDataTypeR214.AddItem ("ทั้งหมด")
         cboDataTypeR214.listindex = 0
      Case "EMSR215", "EMSR216", "EMSR219"
         cboDataType.Clear
         cboDataType.AddItem ("แสดงข้อมูลการเช่า")
         cboDataType.AddItem ("แสดงข้อมูลการใช้")
         cboDataType.AddItem ("ทั้งหมด")
         cboDataType.listindex = 0
      Case Else
         cboDataType.Clear
         cboDataType.AddItem ("แสดงข้อมูลการเช่า")
         cboDataType.AddItem ("แสดงข้อมูลการใช้")
         cboDataType.AddItem ("ทั้งหมด")
         cboDataType.listindex = 0
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboDataType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboDataType", gErrhandler.LastErrMsg
End Sub

Private Sub LoadCboRenterType(Index As Integer)
On Error GoTo ErrHandle

   cboRenterType(Index).Clear
   
   Select Case mCurrent_Key_Report
      Case "EMSR219"
         cboRenterType(Index).AddItem ("หน่วยงานราชการอื่น")
         cboRenterType(Index).AddItem ("เอกชนนิติบุคคล")
         cboRenterType(Index).AddItem ("บุคคลธรรมดา")
         cboRenterType(Index).AddItem ("ทั้งหมด")
         cboRenterType(Index).listindex = 3
      Case Else
         cboRenterType(Index).AddItem ("หน่วยงานกรมทางหลวง")
         cboRenterType(Index).AddItem ("หน่วยงานราชการอื่น")
         cboRenterType(Index).AddItem ("เอกชนนิติบุคคล")
         cboRenterType(Index).AddItem ("บุคคลธรรมดา")
         cboRenterType(Index).AddItem ("ทั้งหมด")
         cboRenterType(Index).listindex = 4
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboRenterType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboRenterType", gErrhandler.LastErrMsg
End Sub

Private Function GetRenterTypeCode(ctrl As ComboBox) As String
On Error GoTo ErrHandle
'A = หน่วยงานกรมทางหลวง
'b = หน่วยงานรัฐอื่นๆ
'c = เอกชนนิติบุคคล
'd = บุคคลธรรมดา

   Select Case ctrl.Text
      Case "หน่วยงานกรมทางหลวง": GetRenterTypeCode = "A"
      Case "หน่วยงานราชการอื่น": GetRenterTypeCode = "B"
      Case "เอกชนนิติบุคคล": GetRenterTypeCode = "C"
      Case "บุคคลธรรมดา": GetRenterTypeCode = "D"
      
      Case "ทั้งหมด": GetRenterTypeCode = ""
      Case Else:
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRenterTypeCode")
   Err.Raise gErrhandler.LastErrNo, "GetRenterTypeCode", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS225 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub mskOrgCode_Change(Index As Integer)
On Error GoTo ErrHandle
   txtOrgName(Index).Text = ""
   mskOrgCode(Index).tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgcode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrgCode_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String
Dim sSERVICE_OPTION As String
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mskOrgCode(Index).Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = vbKeyReturn Then
      If Not Validate_Org(mskOrgCode(Index), , lblOrg(Index).Caption) Then mLock.UnlockUI: If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
      sSERVICE_OPTION = "I"
      If Not LoadDataOrg(mskOrgCode(Index), lblOrg(Index).Caption, sOrg_name, sOrg_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrgCode(Index).Enabled Then mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrgName(Index).Text = sOrg_name
      mskOrgCode(Index).tag = sOrg_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optOrg_Click()
On Error GoTo ErrHandle
   
   cboRenterType(1).Enabled = False
   txtName.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRenter_Click()
On Error GoTo ErrHandle
   
   cboRenterType(1).Enabled = True
   txtName.Enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optServiceOption_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Select Case Index
      Case C214_OPTION_ORG
         cboRenterType(C214_RENTER_TYPE).Enabled = False
         txtRenterName(C214_RENTER_NAME).Enabled = False
      Case C214_OPTION_RENTER
         cboRenterType(C214_RENTER_TYPE).Enabled = True
         txtRenterName(C214_RENTER_NAME).Enabled = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optServiceOption_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub rdbOrderBy_Click(Index As Integer)
On Error GoTo ErrHandle

Select Case mCurrent_Key_Report

   Case "EMSR215"
      If Index = C215_ORDER_BY_ORG Then
         rdbOrderBy(C215_ORDER_BY_ORG).value = checked
         rdbOrderBy(C215_ORDER_BY_RENTER).value = Unchecked
         cboRenterType(C215_RENTER_TYPE).listindex = 4
         txtRenterName(C215_RENTER_NAME).Text = ""
         txtRenterCode.Text = ""
         cboRenterType(C215_RENTER_TYPE).Enabled = False
         txtRenterName(C215_RENTER_NAME).Enabled = False
         txtRenterCode.Enabled = False
         cmdRenterCode.Enabled = False
      Else
         rdbOrderBy(C215_ORDER_BY_ORG).value = Unchecked
         rdbOrderBy(C215_ORDER_BY_RENTER).value = checked
         txtRenterName(C215_RENTER_NAME).Text = ""
         txtRenterCode.Text = ""
         cboRenterType(C215_RENTER_TYPE).Enabled = True
         txtRenterName(C215_RENTER_NAME).Enabled = True
         txtRenterCode.Enabled = True
         cmdRenterCode.Enabled = True
      End If
      
   Case "EMSR216"
      If Index = C215_ORDER_BY_ORG Then
         rdbOrderBy(C215_ORDER_BY_ORG).value = checked
         rdbOrderBy(C215_ORDER_BY_RENTER).value = Unchecked
         cboRenterType(C215_RENTER_TYPE).listindex = 4
         txtRenterName(C215_RENTER_NAME).Text = ""
         txtRenterCode.Text = ""
         cboRenterType(C215_RENTER_TYPE).Enabled = False
         txtRenterName(C215_RENTER_NAME).Enabled = False
         txtRenterCode.Enabled = False
         cmdRenterCode.Enabled = False
      Else
         rdbOrderBy(C215_ORDER_BY_ORG).value = Unchecked
         rdbOrderBy(C215_ORDER_BY_RENTER).value = checked
         txtRenterName(C215_RENTER_NAME).Text = ""
         txtRenterCode.Text = ""
         cboRenterType(C215_RENTER_TYPE).Enabled = True
         txtRenterName(C215_RENTER_NAME).Enabled = True
         txtRenterCode.Enabled = True
         cmdRenterCode.Enabled = True
      End If
   
   Case "EMSR219"
      If Index = C215_ORDER_BY_ORG Then
         rdbOrderBy(C215_ORDER_BY_ORG).value = checked
         rdbOrderBy(C215_ORDER_BY_RENTER).value = Unchecked
         cboRenterType(C215_RENTER_TYPE).listindex = 3
         txtRenterName(C215_RENTER_NAME).Text = ""
         txtRenterCode.Text = ""
         cboRenterType(C215_RENTER_TYPE).Enabled = False
         txtRenterName(C215_RENTER_NAME).Enabled = False
         txtRenterCode.Enabled = False
         cmdRenterCode.Enabled = False
      Else
         rdbOrderBy(C215_ORDER_BY_ORG).value = Unchecked
         rdbOrderBy(C215_ORDER_BY_RENTER).value = checked
         txtRenterName(C215_RENTER_NAME).Text = ""
         txtRenterCode.Text = ""
         cboRenterType(C215_RENTER_TYPE).Enabled = True
         txtRenterName(C215_RENTER_NAME).Enabled = True
         txtRenterCode.Enabled = True
         cmdRenterCode.Enabled = True
      End If
   
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "rdbOrderBy_Click")
   Err.Raise gErrhandler.LastErrNo, "rdbOrderBy_Click", gErrhandler.LastErrMsg
End Sub

Private Sub treeReport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call TreenReportClick
       
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadPermissionToTree()
On Error GoTo ErrHandle
   Dim i As Integer
   Dim j As Long
   Dim blnErr As Boolean
   Dim aPermission() As Type_Permission
   If Not CHECK_PERMISSION Then
      GoTo BEFORE_EXIT
   End If

   If Not SEC_GetPermission(SCREEN_ID & "-" & gCurrBudgetEquipType, aPermission) Then
      blnErr = True
   End If
   For i = 1 To treeReport.Nodes.count
      If blnErr Then 'Cannot get permission
         treeReport.Nodes(i).tag = gPERMISSION_DISABLED
      Else
         For j = LBound(aPermission()) To UBound(aPermission()) 'Find that Ctrl have permission ?
            If treeReport.Nodes(i).Key & "-" & gCurrBudgetEquipType = aPermission(j).ObjectCode Then
               treeReport.Nodes(i).tag = aPermission(j).Status

               Exit For
            End If
         Next j
      End If
   Next i
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadPermissionToTree")
   Err.Raise gErrhandler.LastErrNo, "LoadPermissionToTree", gErrhandler.LastErrMsg
End Sub

Private Sub TreenReportClick()
On Error GoTo ErrHandle
Dim i As Integer
Dim posCaptionCut As Integer

   Call ClearField
   Call SetHide_fram 'ซ่อน
   mCurrent_Key_Report = treeReport.SelectedItem.Key
   cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   CmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   
'   If chkToFile.value = 1 Then
'      cmdToFile.Enabled = True
'      If Not treeReport.SelectedItem Is Nothing Then
'         txtToFile.Text = gAppPathReport & mCurrent_Key_Report & ".txt"
'      End If
'   Else
'      cmdToFile.Enabled = False
'      txtToFile.Text = ""
'   End If
   
   chkToFile.value = Unchecked
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   txtToFile.Text = ""
   
   If Left$(treeReport.Nodes(treeReport.SelectedItem.Index).tag, 1) = gPERMISSION_DISABLED Then
      CmdPreview.Enabled = False
      cmdPrint.Enabled = False
      fraFile.Enabled = False
   Else
      CmdPreview.Enabled = True
      cmdPrint.Enabled = True
      fraFile.Enabled = True
   End If
   'หัว รายงาน
'   Call SetMode(Me, Initial)


   Select Case mCurrent_Key_Report
      
      Case "EMSR201"
         fraReport(1).Visible = True
         cmdDate(C201_DATE_TO).Visible = True
         mskDate(C201_DATE_TO).Enabled = True
         mLock.UnlockUI
         
         mskDohNo(4).Mask = GetDohMask
         mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(0).Text = gUser.ORG_NAME
         mskOrgCode(0).tag = gUser.ORG_ID
         
         mskDate(0).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR202"
         fraReport(0).Visible = True
         lblDataTypeR202.Visible = True
         cboDataTypeR202.Visible = True
         fraOrderR202.Height = cboDataTypeR202.top + cboDataTypeR202.Height + 240
         
         mskOrgCode(10).Mask = "AAA-##"
         Call LoadCboRenterType(C202_RENTER_TYPE)
         Call LoadCboDataType
         
         mLock.UnlockUI
         
         txtYear(5).Text = gUser.Default_Budget_Year
         mskOrgCode(10).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(10).Text = gUser.ORG_NAME
         mskOrgCode(10).tag = gUser.ORG_ID
         optOrg.value = True
         cboRenterType(1).Enabled = False
         txtName.Enabled = False
         
         txtYear(5).SetFocus
         FlagSelectRpt = True

      Case "EMSR203"
         fraReport(2).Visible = True
         mLock.UnlockUI
         
         mskDohNo(1).Mask = GetDohMask
         txtYear(6).Text = gUser.Default_Budget_Year
         mskOrgCode(12).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(12).Text = gUser.ORG_NAME
         mskOrgCode(12).tag = gUser.ORG_ID
         
         txtYear(6).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR204"
         fraReport(10).Visible = True
         mLock.UnlockUI
         
         txtYear(18).Text = gUser.Default_Budget_Year
         
         txtYear(C204_YEAR).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR205"
         fraReport(3).Visible = True
         mLock.UnlockUI
         
         txtYear(1).Text = gUser.Default_Budget_Year
         mskOrgCode(6).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(6).Text = gUser.ORG_NAME
         mskOrgCode(6).tag = gUser.ORG_ID
         
         txtYear(1).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR206"
         fraReport(4).Visible = True
         mLock.UnlockUI
         
         txtYear(7).Text = gUser.Default_Budget_Year
         txtEqGroupCode(5).Enabled = False
         txtEqGroupCode(4).Enabled = False
         
         txtYear(7).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR207"
         fraReport(4).Visible = True
         mLock.UnlockUI
         
         txtYear(7).Text = gUser.Default_Budget_Year
         txtEqGroupCode(5).Enabled = False
         txtEqGroupCode(4).Enabled = False
         
         txtYear(7).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR208"
         fraReport(3).Visible = True
         mLock.UnlockUI
         
         txtYear(1).Text = gUser.Default_Budget_Year
         mskOrgCode(6).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(6).Text = gUser.ORG_NAME
         mskOrgCode(6).tag = gUser.ORG_ID
         
         txtYear(1).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR209"
         fraReport(5).Visible = True
         mLock.UnlockUI
         
         txtYear(0).Text = gUser.Default_Budget_Year
         mskOrgCode(4).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(4).Text = gUser.ORG_NAME
         mskOrgCode(4).tag = gUser.ORG_ID
         
         txtYear(0).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR210"
         fraReport(6).Visible = True
         mLock.UnlockUI
         
         txtYear(4).Text = gUser.Default_Budget_Year
         
         txtYear(4).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR211" ' รายงานน้ำมันเชื้อเพลิง
         Dim pFormatMachine As String
         If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
            pFormatMachine = gConstMachineMask9
            'pFormatMachine = gConstMachineFormat9
         Else
            pFormatMachine = gConstMachineMask8
            'pFormatMachine = gConstMachineFormat8
         End If
         fraReport(11).Visible = True
         mskDohNo(C211_DOH_NO).Mask = pFormatMachine
         mLock.UnlockUI
         
         txtYear(C211_BUDGET_YEAR).Text = gUser.Default_Budget_Year
         mskOrgCode(C211_ORG_CODE_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(C211_ORG_CODE_FROM).Text = gUser.ORG_NAME
         mskOrgCode(C211_ORG_CODE_FROM).tag = gUser.ORG_ID
         
         txtYear(C211_BUDGET_YEAR).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR212"
         fraReport(7).Visible = True
         mLock.UnlockUI
         
         mskOrgCode(C212_ORG_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(C212_ORG_FROM).Text = gUser.ORG_NAME
         mskOrgCode(C212_ORG_FROM).tag = gUser.ORG_ID
         
         mskDate(2).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR213"
         fraReport(7).Visible = True
         mLock.UnlockUI
         
         mskOrgCode(C213_ORG_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(C213_ORG_FROM).Text = gUser.ORG_NAME
         mskOrgCode(C213_ORG_FROM).tag = gUser.ORG_ID
         
         mskDate(2).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR214"
         fraReport(9).Visible = True
         optServiceOption(C214_OPTION_ORG).value = True
         lblDataTypeR214.Visible = True
         cboDataTypeR214.Visible = True
         
         Call optServiceOption_Click(C214_OPTION_ORG)
         Call LoadCboRenterType(C214_RENTER_TYPE)
         Call LoadCboDataType
         mLock.UnlockUI
         
         mskDohNo(2).Mask = GetDohMask
         txtYear(C214_YEAR).Text = gUser.Default_Budget_Year
         mskOrgCode(C214_ORG_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(C214_ORG_FROM).Text = gUser.ORG_NAME
         mskOrgCode(C214_ORG_FROM).tag = gUser.ORG_ID
         
         txtYear(3).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR215", "EMSR216"
         fraReport(15).Visible = True
         
         'Visible or Hide Condition
         lblYear(C215_BUDGET_YEAR).Visible = True
         txtYear(C215_BUDGET_YEAR).Visible = True
         lblMonth(C215_MONTH_FR).Visible = True
         cboMonth(C215_MONTH_FR).Visible = True
         lblYear(C215_YEAR_FR).Visible = True
         txtYear(C215_YEAR_FR).Visible = True
         lblMonth(C215_MONTH_TO).Visible = True
         cboMonth(C215_MONTH_TO).Visible = True
         lblYear(C215_YEAR_TO).Visible = True
         txtYear(C215_YEAR_TO).Visible = True
         lblDataType.Visible = True
         cboDataType.Visible = True
         fraOrder.Height = cboDataType.top + cboDataType.Height + 240
         
         'Set Position
         lblOrg(C215_ORG_CODE_FR).top = lblLineR215(3).top
         mskOrgCode(C215_ORG_CODE_FR).top = lblLineR215(3).top
         cmdOrg(C215_ORG_CODE_FR).top = lblLineR215(3).top
         txtOrgName(C215_ORG_CODE_FR).top = lblLineR215(3).top
         
         lblOrg(C215_ORG_CODE_TO).top = lblLineR215(4).top
         mskOrgCode(C215_ORG_CODE_TO).top = lblLineR215(4).top
         cmdOrg(C215_ORG_CODE_TO).top = lblLineR215(4).top
         txtOrgName(C215_ORG_CODE_TO).top = lblLineR215(4).top
         
         fraOrder.top = lblLineR215(5).top
         
         'Load Data
         mskOrgCode(C215_ORG_CODE_FR).Mask = gConstOrg
         Call LoadCboDataType
         cboRenterType(C215_RENTER_TYPE).Clear
         Call LoadCboRenterType(C215_RENTER_TYPE)
         Call rdbOrderBy_Click(C215_ORDER_BY_ORG)
         mLock.UnlockUI
         
         txtYear(C215_BUDGET_YEAR).Text = gUser.Default_Budget_Year
         mskOrgCode(C215_ORG_CODE_FR).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(C215_ORG_CODE_FR).Text = gUser.ORG_NAME
         mskOrgCode(C215_ORG_CODE_FR).tag = gUser.ORG_ID
         
         txtYear(C215_BUDGET_YEAR).SetFocus
         FlagSelectRpt = True
         
      Case "EMSR217"
         fraReport(12).Visible = True
         mLock.UnlockUI
         
         mskDohNo(3).Mask = GetDohMask
         mskOrgCode(C217_RENT_ORG_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(C217_RENT_ORG_FROM).Text = gUser.ORG_NAME
         mskOrgCode(C217_RENT_ORG_FROM).tag = gUser.ORG_ID
         
         mskDate(C217_CON_DATE_FROM).SetFocus
         FlagSelectRpt = True
         
         
      Case "EMSR218"
         fraReport(13).Visible = True
         mLock.UnlockUI
         
         cboInvFlag.Clear
         cboInvFlag.AddItem "ทั้งหมด"
         cboInvFlag.AddItem "ออกใบแจ้งหนี้แล้ว"
         cboInvFlag.AddItem "ยังไม่ออกใบแจ้งหนี้"
         cboInvFlag.listindex = 0
         
         mskOrgCode(C218_RENT_ORG_ID).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(C218_RENT_ORG_ID).Text = gUser.ORG_NAME
         mskOrgCode(C218_RENT_ORG_ID).tag = gUser.ORG_ID
         
         mskDate(C218_SEND_DATE_FR).SetFocus
         FlagSelectRpt = True
         
         
      Case "EMSR219"
         fraReport(15).Visible = True
         
         'Visible or Hide Condition
         lblYear(C215_BUDGET_YEAR).Visible = True
         txtYear(C215_BUDGET_YEAR).Visible = True
         lblMonth(C215_MONTH_FR).Visible = True
         cboMonth(C215_MONTH_FR).Visible = True
         lblYear(C215_YEAR_FR).Visible = True
         txtYear(C215_YEAR_FR).Visible = True
         lblMonth(C215_MONTH_TO).Visible = True
         cboMonth(C215_MONTH_TO).Visible = True
         lblYear(C215_YEAR_TO).Visible = True
         txtYear(C215_YEAR_TO).Visible = True
         lblDataType.Visible = False
         cboDataType.Visible = False
         fraOrder.Height = txtRenterCode.top + txtRenterCode.Height + 240
         
         lblOrg(C215_ORG_CODE_FR).top = lblLineR215(3).top
         mskOrgCode(C215_ORG_CODE_FR).top = lblLineR215(3).top
         cmdOrg(C215_ORG_CODE_FR).top = lblLineR215(3).top
         txtOrgName(C215_ORG_CODE_FR).top = lblLineR215(3).top
         
         lblOrg(C215_ORG_CODE_TO).top = lblLineR215(4).top
         mskOrgCode(C215_ORG_CODE_TO).top = lblLineR215(4).top
         cmdOrg(C215_ORG_CODE_TO).top = lblLineR215(4).top
         txtOrgName(C215_ORG_CODE_TO).top = lblLineR215(4).top
         
         fraOrder.top = lblLineR215(5).top
         
         'Load Data
         mskOrgCode(C215_ORG_CODE_FR).Mask = gConstOrg
         Call LoadCboDataType
         cboRenterType(C215_RENTER_TYPE).Clear
         Call LoadCboRenterType(C215_RENTER_TYPE)
         Call rdbOrderBy_Click(C215_ORDER_BY_ORG)
         
         mLock.UnlockUI
         txtYear(C215_BUDGET_YEAR).Text = gUser.Default_Budget_Year
         mskOrgCode(C215_ORG_CODE_FR).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(C215_ORG_CODE_FR).Text = gUser.ORG_NAME
         mskOrgCode(C215_ORG_CODE_FR).tag = gUser.ORG_ID
         
         If mskOrgCode(C215_ORG_CODE_FR).Enabled = True And mskOrgCode(C215_ORG_CODE_FR).Visible = True Then
            mskOrgCode(C215_ORG_CODE_FR).SetFocus
         End If
         
         FlagSelectRpt = True
   End Select
   
   If mCurrent_Key_Report = "EMSR202" Or mCurrent_Key_Report = "EMSR214" Or mCurrent_Key_Report = "EMSR215" Or mCurrent_Key_Report = "EMSR216" Then
      posCaptionCut = InStr(1, treeReport.SelectedItem.Text, "(ส่งฝ่ายบัญชี)")
      If posCaptionCut > 0 Then
         lblReport.Caption = Trim$(Mid$(treeReport.SelectedItem.Text, 1, posCaptionCut - 1)) & Space(1) & "(" & mCurrent_Key_Report & ")"
      Else
       lblReport.Caption = treeReport.SelectedItem.Text & Space(1) & "(" & mCurrent_Key_Report & ")"
      End If
   Else
      lblReport.Caption = treeReport.SelectedItem.Text & Space(1) & "(" & mCurrent_Key_Report & ")"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreenReportClick")
   Err.Raise gErrhandler.LastErrNo, "TreenReportClick", gErrhandler.LastErrMsg
End Sub


Private Sub AddTaxDate(iCombo As Integer)
Dim i As Integer
On Error Resume Next

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With cboMonth(iCombo)
      .Clear
      .AddItem ""
      For i = 1 To 3
         .AddItem LongMonthTH(i + 9)
      Next
      For i = 4 To 12
         .AddItem LongMonthTH(i - 3)
      Next
      .listindex = 0
   End With
End Sub

Private Sub treeReport_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call TreenReportClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqGroupCode_Change(Index As Integer)
On Error GoTo ErrHandle
   txtEqGroupName(Index).Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_Change(Index As Integer)
On Error GoTo ErrHandle
   txtEqTypeName(Index).Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetEqRentGroup(Index As Integer, eqTypeCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim rentGrpCode As String
Dim sOutput As String

   GetEqRentGroup = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   rentGrpCode = Trim$(txtEqGroupCode(Index).Text)
   
   If Len(rentGrpCode) <> 2 Then
      Call MsgBox(GetMsg(Invalid_Data, lblEqGroup(Index).Caption, ""))
      txtEqGroupCode(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", eqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", rentGrpCode) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "กลุ่มเครื่องจักรกล") Then
      GoTo BEFORE_EXIT
   End If
   
   txtEqGroupName(Index).Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   GetEqRentGroup = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipType")
   Err.Raise gErrhandler.LastErrNo, "GetEquipType", gErrhandler.LastErrMsg
End Function

Private Function GetEquipType(Index As Integer) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetEquipType = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtEqTypeCode(Index).Text)
   If Len(sCode) <> 2 Then
      Call MsgBox(GetMsg(Invalid_Data, lblEqType(Index).Caption, ""))
      txtEqTypeCode(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSASc, rcode) Then
      txtEqTypeCode(Index).SetFocus
      GoTo BEFORE_EXIT
   End If

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") <> "Y" Then
      Call MsgBox("รหัสเครื่องจักรกลดังกล่าวไม่ได้ใช้งานแล้ว", vbCritical, MSG_TITLE_EXCLAMATION)
      txtEqTypeCode(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sOutput = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   txtEqTypeName(Index).Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   GetEquipType = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipType")
   Err.Raise gErrhandler.LastErrNo, "GetEquipType", gErrhandler.LastErrMsg
End Function

Private Sub txtEqTypeCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If KeyAscii = vbKeyReturn Then
      If Not txtEqTypeCode(Index).ValidateInput("รหัสเครื่องจักรกล", True) Then
         GoTo BEFORE_EXIT
      End If
      Call GetEquipType(Index)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtProdNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqGroupCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim eqTypeCode As String
   If KeyAscii = vbKeyReturn Then
      If Not txtEqGroupCode(Index).ValidateInput("กลุ่มเครื่องจักรกล", True) Then
         GoTo BEFORE_EXIT
      End If
      
      If mCurrent_Key_Report = "EMSR201" Then
         If Not txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).ValidateInput("รหัสเครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If
         eqTypeCode = txtEqTypeCode(C201_EQ_TYPE_CODE_FROM).Text
      ElseIf mCurrent_Key_Report = "EMSR206" Then
         If Not txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).ValidateInput("รหัสเครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If
         eqTypeCode = txtEqTypeCode(C206_EQ_TYPE_CODE_FROM).Text
      ElseIf mCurrent_Key_Report = "EMSR207" Then
         If Not txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).ValidateInput("รหัสเครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If
         eqTypeCode = txtEqTypeCode(C207_EQ_TYPE_CODE_FROM).Text
      ElseIf mCurrent_Key_Report = "EMSR209" Then
         If Not txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).ValidateInput("รหัสเครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If
         eqTypeCode = txtEqTypeCode(C209_EQ_TYPE_CODE_FROM).Text
      ElseIf mCurrent_Key_Report = "EMSR210" Then
         If Not txtEqTypeCode(C210_EQ_TYPE_CODE_FROM).ValidateInput("รหัสเครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If
         eqTypeCode = txtEqTypeCode(C210_EQ_TYPE_CODE_FROM).Text
      ElseIf mCurrent_Key_Report = "EMSR211" Then
         If Not txtEqTypeCode(C211_EQ_TYPE_CODE_FR).ValidateInput("รหัสเครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If
         eqTypeCode = txtEqTypeCode(C211_EQ_TYPE_CODE_FR).Text
      ElseIf mCurrent_Key_Report = "EMSR214" Then
         If Not txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).ValidateInput("รหัสเครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If
         eqTypeCode = txtEqTypeCode(C214_EQ_TYPE_CODE_FROM).Text
      End If
      
      Call GetEqRentGroup(Index, eqTypeCode)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtProdNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function Validate_Year(pData As String) As Boolean
On Error GoTo ErrHandle
   
   Validate_Year = False
   
   If Not IsNumeric(pData) Or Len(pData) <> 4 Or val(pData) < val(gConstYearLimit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [YYYY ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   Validate_Year = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Year")
   Err.Raise gErrhandler.LastErrNo, "Validate_Year", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ShowEqGroup(txtEqTypeCodeF As SmartTextBox, txtEqTypeCodeT As SmartTextBox, txtEqGrpCodeF As SmartTextBox, txtEqGrpCodeT As SmartTextBox, cmdEqGrpF As CommandButton, cmdEqGrpT As CommandButton)
   On Error GoTo ErrHandle
      
   If Len(txtEqTypeCodeF.Text) > 0 Then
      If Len(txtEqTypeCodeT.Text) > 0 Then
         If txtEqTypeCodeF.Text <> txtEqTypeCodeT.Text Then
            txtEqGrpCodeF.Text = ""
            txtEqGrpCodeT.Text = ""
            txtEqGrpCodeF.Enabled = False
            txtEqGrpCodeT.Enabled = False
            cmdEqGrpF.Enabled = False
            cmdEqGrpT.Enabled = False
         Else
            txtEqGrpCodeF.Enabled = True
            txtEqGrpCodeT.Enabled = True
            cmdEqGrpF.Enabled = True
            cmdEqGrpT.Enabled = True
         End If
      Else
         txtEqGrpCodeF.Enabled = True
         txtEqGrpCodeT.Enabled = True
         cmdEqGrpF.Enabled = True
         cmdEqGrpT.Enabled = True
      End If
   Else
      txtEqGrpCodeF.Text = ""
      txtEqGrpCodeT.Text = ""
      txtEqGrpCodeF.Enabled = False
      txtEqGrpCodeT.Enabled = False
      cmdEqGrpF.Enabled = False
      cmdEqGrpT.Enabled = False
   End If
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowEqGroup")
   Err.Raise gErrhandler.LastErrNo, "ShowEqGroup", gErrhandler.LastErrMsg
End Sub


Private Sub txtEqTypeCode_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mCurrent_Key_Report = "EMSR201" Then
       Call ShowEqGroup(txtEqTypeCode(C201_EQ_TYPE_CODE_FROM), txtEqTypeCode(C201_EQ_TYPE_CODE_TO), txtEqGroupCode(C201_EQ_GROUP_CODE_FROM), txtEqGroupCode(C201_EQ_GROUP_CODE_TO), cmdEqGroup(C201_EQ_GROUP_CODE_FROM), cmdEqGroup(C201_EQ_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR206" Or mCurrent_Key_Report = "EMSR207" Then
      Call ShowEqGroup(txtEqTypeCode(C206_EQ_TYPE_CODE_FROM), txtEqTypeCode(C206_EQ_TYPE_CODE_TO), txtEqGroupCode(C206_RENT_GROUP_CODE_FR), txtEqGroupCode(C206_RENT_GROUP_CODE_TO), cmdEqGroup(C206_RENT_GROUP_CODE_FR), cmdEqGroup(C206_RENT_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR209" Then
      Call ShowEqGroup(txtEqTypeCode(C209_EQ_TYPE_CODE_FROM), txtEqTypeCode(C209_EQ_TYPE_CODE_TO), txtEqGroupCode(C209_EQ_GROUP_CODE_FROM), txtEqGroupCode(C209_EQ_GROUP_CODE_TO), cmdEqGroup(C209_EQ_GROUP_CODE_FROM), cmdEqGroup(C209_EQ_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR210" Then
      Call ShowEqGroup(txtEqTypeCode(C210_EQ_TYPE_CODE_FROM), txtEqTypeCode(C210_EQ_TYPE_CODE_TO), txtEqGroupCode(C210_EQ_GROUP_CODE_FROM), txtEqGroupCode(C210_EQ_GROUP_CODE_TO), cmdEqGroup(C210_EQ_GROUP_CODE_FROM), cmdEqGroup(C210_EQ_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR211" Then
       Call ShowEqGroup(txtEqTypeCode(C211_EQ_TYPE_CODE_FR), txtEqTypeCode(C211_EQ_TYPE_CODE_TO), txtEqGroupCode(C211_RENT_GROUP_CODE_FR), txtEqGroupCode(C211_RENT_GROUP_CODE_TO), cmdEqGroup(C211_RENT_GROUP_CODE_FR), cmdEqGroup(C211_RENT_GROUP_CODE_TO))
   ElseIf mCurrent_Key_Report = "EMSR214" Then
       Call ShowEqGroup(txtEqTypeCode(C214_EQ_TYPE_CODE_FROM), txtEqTypeCode(C214_EQ_TYPE_CODE_TO), txtEqGroupCode(C214_EQ_GROUP_CODE_FROM), txtEqGroupCode(C214_EQ_GROUP_CODE_TO), cmdEqGroup(C214_EQ_GROUP_CODE_FROM), cmdEqGroup(C214_EQ_GROUP_CODE_TO))
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtProdNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdDohNo_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim frm As frmEMSS128
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then Unload frm: GoTo BEFORE_EXIT
      mskDohNo(Index).Text = frm.DOH_NO
   End If
   mLock.UnlockUI: If mskDohNo(Index).Enabled Then mskDohNo(Index).SetFocus
   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetDataDohId(ByVal Index As Long, ByRef pDohID As String, Optional ByVal isRequire As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   GetDataDohId = False
   
   If Not modUtil.Validate_Machine(mskDohNo(Index), isRequire, lblDohNo(Index).Caption) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modMain.LoadDataMskDoh_id(mskDohNo(Index), lblDohNo(Index).Caption, pDohID) Then
      GoTo BEFORE_EXIT
   End If
      
   GetDataDohId = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDohId")
   Err.Raise gErrhandler.LastErrNo, "GetDataDohId", gErrhandler.LastErrMsg
End Function

Private Function EncodeInvFlag(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         EncodeInvFlag = ""
      Case 1
         EncodeInvFlag = "Y"
      Case 2
         EncodeInvFlag = "N"
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeInvFlag")
   Err.Raise gErrhandler.LastErrNo, "EncodeInvFlag", gErrhandler.LastErrMsg
End Function

Private Function ValidateBudgetMonthYear_Old(monthFrom As Integer, monthTo As Integer, yearFrom As String, yearTo As String, BUDGETYEAR As String) As Boolean
On Error GoTo ErrHandle
   
   ValidateBudgetMonthYear_Old = False
   
   If monthFrom < 1 Or monthTo < 1 Then
      ValidateBudgetMonthYear_Old = True
      GoTo BEFORE_EXIT
   End If
   
   If (monthFrom < 4 And val(yearFrom) <> val(BUDGETYEAR) - 1) _
      Or (monthFrom >= 4 And yearFrom <> BUDGETYEAR) Then
      Call MsgBox(GetMsg(Invalid_Data, "เดือนปีเริ่มต้น", "เดือนปีเริ่มต้น ต้องอยู่ในปีงบประมาณที่ระบุ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If (monthTo < 4 And val(yearTo) <> val(BUDGETYEAR) - 1) _
      Or (monthTo >= 4 And yearTo <> BUDGETYEAR) Then
      Call MsgBox(GetMsg(Invalid_Data, "เดือนปีสิ้นสุด", "เดือนปีสิ้นสุด ต้องอยู่ในปีงบประมาณที่ระบุ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If monthFrom > monthTo Then
      Call MsgBox(GetMsg(Invalid_Data, "เดือนปีเริ่มต้น", "เดือนปีเริ่มต้น ต้องไม่มากกว่า เดือนปีสิ้นสุด"), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   ValidateBudgetMonthYear_Old = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBudgetMonthYear_Old")
   Err.Raise gErrhandler.LastErrNo, "ValidateBudgetMonthYear_Old", gErrhandler.LastErrMsg
End Function

Private Function ValidateBudgetMonthYear(idxMonthFr As Integer, idxYearFr As Integer, idxMonthTo As Integer, idxYearTo As Integer, idxTxtBudgetYear As Integer) As Boolean
On Error GoTo ErrHandle
'   Dim monthFrom As Integer
'   Dim monthTo As Integer
'   Dim yearFrom As String
'   Dim yearTo As String
'   Dim BUDGETYEAR As String

   'monthFrom = cboMonth(idxMonthFr).listindex
   'monthTo = cboMonth(idxMonthTo).listindex
   'yearFrom = txtYear(idxYearFr).Text
   'yearTo = txtYear(idxYearTo).Text
   'BUDGETYEAR = txtYear(idxTxtBudgetYear).Text
   
   ValidateBudgetMonthYear = False
   
   '======= Validate Budget Year =========
   If Len(Trim$(txtYear(idxTxtBudgetYear).Text)) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, lblYear(idxTxtBudgetYear).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(idxTxtBudgetYear).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Year(txtYear(idxTxtBudgetYear).Text) Then
      txtYear(idxTxtBudgetYear).SetFocus
      GoTo BEFORE_EXIT
   End If
   '==================================

   If Trim$(cboMonth(idxMonthFr).Text) <> "" Then
      If Len(Trim(txtYear(idxYearFr).Text)) <> 4 Then
         Call MsgBox(GetMsg(Invalid_Data, lblYear(idxYearFr).Caption, " ข้อมูลต้องมี 4 หลัก"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtYear(idxYearFr).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(cboMonth(idxMonthTo).Text) <> "" Then
      If Len(Trim(txtYear(idxYearTo).Text)) <> 4 Then
         Call MsgBox(GetMsg(Invalid_Data, lblYear(idxYearTo).Caption, " ข้อมูลต้องมี 4 หลัก"), vbExclamation, MSG_TITLE_EXCLAMATION)
         txtYear(idxYearTo).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Len(txtYear(idxYearFr).Text) > 0 And cboMonth(idxMonthFr).listindex < 1 Then
      Call MsgBox(GetMsg(Missing_Data, lblMonth(idxMonthFr).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      cboMonth(idxMonthFr).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtYear(idxYearFr).Text) = 0 And cboMonth(idxMonthFr).listindex >= 1 Then
      Call MsgBox(GetMsg(Missing_Data, lblYear(idxYearFr).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(idxYearFr).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtYear(idxYearTo).Text) > 0 And cboMonth(idxMonthTo).listindex < 1 Then
      Call MsgBox(GetMsg(Missing_Data, lblMonth(idxMonthTo).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      cboMonth(idxMonthTo).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtYear(idxYearTo).Text) = 0 And cboMonth(idxMonthTo).listindex >= 1 Then
      Call MsgBox(GetMsg(Missing_Data, lblYear(idxYearTo).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(idxYearTo).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Len(txtYear(idxYearFr).Text) > 0 And cboMonth(idxMonthFr).listindex >= 1 Then
      If Len(txtYear(idxYearTo).Text) = 0 And cboMonth(idxMonthTo).listindex < 1 Then
         cboMonth(idxMonthTo).listindex = cboMonth(idxMonthFr).listindex
         txtYear(idxYearTo).Text = txtYear(idxYearFr).Text
      End If
   End If

   If Len(txtYear(idxYearTo).Text) > 0 And cboMonth(idxMonthTo).listindex >= 1 Then
      If Len(txtYear(idxYearFr).Text) = 0 And cboMonth(idxMonthFr).listindex < 1 Then
         cboMonth(idxMonthFr).listindex = cboMonth(idxMonthTo).listindex
         txtYear(idxYearFr).Text = txtYear(idxYearTo).Text
      End If
   End If
   
   If cboMonth(idxMonthFr).listindex < 1 Or cboMonth(idxMonthTo).listindex < 1 Then
      ValidateBudgetMonthYear = True
      GoTo BEFORE_EXIT
   End If
   
   If (cboMonth(idxMonthFr).listindex < 4 And val(txtYear(idxYearFr).Text) <> val(txtYear(idxTxtBudgetYear).Text) - 1) _
      Or (cboMonth(idxMonthFr).listindex >= 4 And txtYear(idxYearFr).Text <> txtYear(idxTxtBudgetYear).Text) Then
      Call MsgBox(GetMsg(Invalid_Data, "เดือนปีเริ่มต้น", "เดือนปีเริ่มต้น ต้องอยู่ในปีงบประมาณที่ระบุ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(idxYearFr).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (cboMonth(idxMonthTo).listindex < 4 And val(txtYear(idxYearTo).Text) <> val(txtYear(idxTxtBudgetYear).Text) - 1) _
      Or (cboMonth(idxMonthTo).listindex >= 4 And txtYear(idxYearTo).Text <> txtYear(idxTxtBudgetYear).Text) Then
      Call MsgBox(GetMsg(Invalid_Data, "เดือนปีสิ้นสุด", "เดือนปีสิ้นสุด ต้องอยู่ในปีงบประมาณที่ระบุ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      txtYear(idxYearTo).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth(idxMonthFr).listindex > cboMonth(idxMonthTo).listindex Then
      Call MsgBox(GetMsg(Invalid_Data, "เดือนปีเริ่มต้น", "เดือนปีเริ่มต้น ต้องไม่มากกว่า เดือนปีสิ้นสุด"), vbExclamation, MSG_TITLE_EXCLAMATION)
      cboMonth(idxMonthFr).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateBudgetMonthYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBudgetMonthYear")
   Err.Raise gErrhandler.LastErrNo, "ValidateBudgetMonthYear", gErrhandler.LastErrMsg
End Function

Private Sub SetCboRenterType(ByVal sRenterType As String)
Dim k As Long
   k = -1
   
   If mCurrent_Key_Report = "EMSR219" Then
      Select Case sRenterType
         Case RENTER_TYPE_CODE_B: k = 0
         Case RENTER_TYPE_CODE_C: k = 1
         Case RENTER_TYPE_CODE_D: k = 2
         Case Else: k = 3
      End Select
   Else
      Select Case sRenterType
         Case RENTER_TYPE_CODE_A: k = 0
         Case RENTER_TYPE_CODE_B: k = 1
         Case RENTER_TYPE_CODE_C: k = 2
         Case RENTER_TYPE_CODE_D: k = 3
         Case Else: k = 4
      End Select
   End If
   
   
   cboRenterType(C215_RENTER_TYPE).listindex = k
End Sub

Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD_In) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENTER_TYPE", GetRenterTypeCode(cboRenterType(C215_RENTER_TYPE))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_In, "RENTER_CODE", txtRenterCode.Text) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_GetRenter", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   txtRenterCode.Text = SASDGetValue(gSASc, pSASD_Out, "RENTER_CODE")
   txtRenterName(C215_RENTER_NAME).Text = SASDGetValue(gSASc, pSASD_Out, "RENTER_TITLE_NAME") & SASDGetValue(gSASc, pSASD_Out, "RENTER_FIRST_NAME") & SASDGetValue(gSASc, pSASD_Out, "RENTER_LAST_NAME")
   If Not mLock Is Nothing Then mLock.UnlockUI
BEFORE_EXIT:
   On Error Resume Next
   Call CallSASDFree(gSASc, pSASD_In, pSASD_Out)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetRenter")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub
