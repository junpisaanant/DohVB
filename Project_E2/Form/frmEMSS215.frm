VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS215 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7155
   ClientLeft      =   -45
   ClientTop       =   1650
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   ScaleHeight     =   7155
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1530
      TabIndex        =   36
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   27
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   375
         Left            =   5430
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   180
         Width           =   4155
         _ExtentX        =   7329
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10260
      TabIndex        =   30
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   26
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2535
      Left            =   120
      TabIndex        =   31
      Top             =   0
      Width           =   11475
      Begin VB.ComboBox cboTranStatus 
         Height          =   315
         Left            =   1770
         Style           =   2  'Dropdown List
         TabIndex        =   53
         Top             =   2100
         Width           =   1695
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   3
         Left            =   2505
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   705
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   2
         Left            =   6735
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   705
         Width           =   315
      End
      Begin EMS.SmartTextBox txtToEqTypeName 
         Height          =   315
         Left            =   7065
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   1050
         Width           =   2775
         _ExtentX        =   4895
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
      Begin EMS.SmartTextBox txtFromEqTypeName 
         Height          =   315
         Left            =   2880
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   1050
         Width           =   2655
         _ExtentX        =   4683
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
      Begin EMS.SmartTextBox txtToEqTypeCode 
         Height          =   315
         Left            =   6000
         TabIndex        =   11
         Top             =   1050
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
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
      Begin VB.CommandButton cmdToEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   6720
         TabIndex        =   12
         Top             =   1050
         Width           =   330
      End
      Begin VB.CommandButton cmdFromEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2505
         TabIndex        =   10
         Top             =   1050
         Width           =   330
      End
      Begin EMS.SmartTextBox txtFromEqTypeCode 
         Height          =   315
         Left            =   1770
         TabIndex        =   9
         Top             =   1050
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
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
      Begin EMS.SmartTextBox txtToRentGroupCode 
         Height          =   315
         Left            =   6000
         TabIndex        =   15
         Top             =   1410
         Width           =   705
         _ExtentX        =   1244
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtFromRentGroupCode 
         Height          =   315
         Left            =   1770
         TabIndex        =   13
         Top             =   1410
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.CommandButton cmdFromRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2505
         TabIndex        =   14
         Top             =   1410
         Width           =   330
      End
      Begin VB.CommandButton cmdToRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   6720
         TabIndex        =   16
         Top             =   1410
         Width           =   330
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   6735
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin VB.CommandButton cmdDohNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   1770
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   9450
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   2100
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   7350
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   2100
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2505
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   345
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9930
         TabIndex        =   25
         Top             =   705
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9930
         TabIndex        =   24
         Top             =   345
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   0
         Left            =   2880
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   345
         Width           =   2655
         _ExtentX        =   4683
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
         Left            =   6000
         TabIndex        =   20
         Top             =   2100
         Width           =   1320
         _ExtentX        =   2328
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
         Left            =   8220
         TabIndex        =   22
         Top             =   2100
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   0
         Left            =   1770
         TabIndex        =   1
         Top             =   345
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDohNo 
         Height          =   285
         Left            =   1770
         TabIndex        =   17
         Top             =   1770
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   1
         Left            =   7080
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   360
         Width           =   2760
         _ExtentX        =   4868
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   1
         Left            =   6000
         TabIndex        =   3
         Top             =   360
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtToRentGroupName 
         Height          =   315
         Left            =   7080
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   1410
         Width           =   2760
         _ExtentX        =   4868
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
      Begin EMS.SmartTextBox txtFromRentGroupName 
         Height          =   315
         Left            =   2880
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   1410
         Width           =   2655
         _ExtentX        =   4683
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
      Begin EMS.SmartTextBox txtMfgYear 
         Height          =   315
         Left            =   6000
         TabIndex        =   19
         Top             =   1770
         Width           =   705
         _ExtentX        =   1244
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
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   2
         Left            =   2880
         TabIndex        =   49
         TabStop         =   0   'False
         Top             =   705
         Width           =   2655
         _ExtentX        =   4683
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   2
         Left            =   1770
         TabIndex        =   5
         Top             =   705
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   3
         Left            =   7080
         TabIndex        =   50
         TabStop         =   0   'False
         Top             =   705
         Width           =   2760
         _ExtentX        =   4868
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   3
         Left            =   6000
         TabIndex        =   7
         Top             =   705
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblMonth 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะใบโอนย้าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   465
         TabIndex        =   54
         Top             =   2100
         Width           =   1230
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์ฯผู้รับ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   360
         TabIndex        =   52
         Top             =   705
         Width           =   1335
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000E&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5520
         TabIndex        =   51
         Top             =   705
         Width           =   315
      End
      Begin VB.Label lblEqTypeTo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   5580
         TabIndex        =   46
         Top             =   1050
         Width           =   255
      End
      Begin VB.Label lblEqTypeFrom 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   255
         Left            =   480
         TabIndex        =   45
         Top             =   1050
         Width           =   1215
      End
      Begin VB.Label lblMfgYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี ค.ศ.ที่ผลิต"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4965
         TabIndex        =   44
         Top             =   1770
         Width           =   870
      End
      Begin VB.Label lblFrRentGroup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         Height          =   195
         Left            =   390
         TabIndex        =   43
         Top             =   1410
         Width           =   1305
      End
      Begin VB.Label lblToRentGroup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5655
         TabIndex        =   42
         Top             =   1410
         Width           =   180
      End
      Begin VB.Label lblToRentOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000E&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5520
         TabIndex        =   39
         Top             =   360
         Width           =   315
      End
      Begin VB.Label lblDohNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   37
         Top             =   1770
         Width           =   1605
      End
      Begin VB.Label lblTransDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7875
         TabIndex        =   35
         Top             =   2100
         Width           =   180
      End
      Begin VB.Label lblTransDateFr 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่โอนย้าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5040
         TabIndex        =   34
         Top             =   2100
         Width           =   885
      End
      Begin VB.Label lblFrRentOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์ฯผู้โอน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   360
         TabIndex        =   32
         Top             =   345
         Width           =   1335
      End
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   3855
      Left            =   120
      TabIndex        =   0
      Top             =   2580
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   6800
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      UseEvenOddColor =   -1  'True
      MethodHoldFields=   -1  'True
      AutomaticArrange=   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   6
      Column(1)       =   "frmEMSS215.frx":0000
      Column(2)       =   "frmEMSS215.frx":0148
      Column(3)       =   "frmEMSS215.frx":0278
      Column(4)       =   "frmEMSS215.frx":03A8
      Column(5)       =   "frmEMSS215.frx":04E4
      Column(6)       =   "frmEMSS215.frx":0618
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS215.frx":0740
      FormatStyle(2)  =   "frmEMSS215.frx":0820
      FormatStyle(3)  =   "frmEMSS215.frx":097C
      FormatStyle(4)  =   "frmEMSS215.frx":0A2C
      FormatStyle(5)  =   "frmEMSS215.frx":0AE0
      FormatStyle(6)  =   "frmEMSS215.frx":0BB8
      FormatStyle(7)  =   "frmEMSS215.frx":0C70
      ImageCount      =   0
      PrinterProperties=   "frmEMSS215.frx":0C90
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7620
      Top             =   6570
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS215"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS215"
Private Const SCREEN_ID = "EMSS215"
Private Const TITLE_NAME = "สืบค้นการโอนย้ายระหว่างศูนย์เครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private mORG_ID As String


Private Const S_FLAG_O_DESC = "จัดทำข้อมูล"
Private Const S_FLAG_S_DESC = "อนุมัติส่งแล้ว"
Private Const S_FLAG_C_DESC = "ตรวจรับแล้ว"
Private mClsReport As clsReport
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long
Private mDOH_ID As String
Private mDohNo As String

Private Const CONST_MODE_EQ_TYPE_CODE_1 = "1"
Private Const CONST_MODE_EQ_TYPE_CODE_2 = "2"
Private Const CONST_MODE_RENT_GROUP_CODE_1 = "1"
Private Const CONST_MODE_RENT_GROUP_CODE_2 = "2"
Private Const CONST_MODE_RENT_GROUP_CODE_3 = "3"


Private Const CONST_COL_COUNT = 7
Private Const CONST_COUNT = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_TRANS_DATE = 2
Private Const CONST_REC_DATE = 3
Private Const CONST_DOH_NO = 4
Private Const CONST_FROM_ORG = 5
Private Const CONST_TO_ORG = 6

Private Const CONST_SER_COL_COUNT = 10
Private Const CONST_SER_DOC_NO = 0
Private Const CONST_SER_TRANS_DATE = 1
Private Const CONST_SER_DOH_NO = 2
Private Const CONST_SER_FROM_ORG_CODE = 3
Private Const CONST_SER_FROM_ORG_NAME = 4
Private Const CONST_SER_TO_ORG_CODE = 5
Private Const CONST_SER_TO_ORG_NAME = 6
Private Const CONST_SER_REMARK = 7
Private Const CONST_SER_CAUSE_REC = 8
Private Const CONST_SER_REC_DATE = 9


Private Sub cboTranStatus_Click()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboTranStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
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
   Next
   
   mskOrg(0).Text = gConstOrgFormat
   mskOrg(1).Text = gConstOrgFormat
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDohNo.Text = gConstMachineFormat9
   Else
      mskDohNo.Text = gConstMachineFormat8
   End If
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   cboTranStatus.listindex = 0
   mArray.Clear
   mGridEX.Rebind
   mORG_ID = ""
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If mskOrg(0).Enabled Then mskOrg(0).SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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



'Private Sub cmdDoh_id_Click()
'On Error GoTo ErrHandle
'Dim frm As frmEMSS128
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Screen.MousePointer = vbHourglass
'   Set frm = New frmEMSS128
'   Load frm
'   frm.Show vbModal
'   If Not frm.SelectCancel Then
'      If Trim$(frm.DOH_NO) = "" Then Unload frm: GoTo BEFORE_EXIT
'      mskDoh_no.Text = frm.DOH_NO
'      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
'   End If
'   mLock.UnlockUI: If mskDoh_no.enabled Then mskDoh_no.SetFocus
'   Unload frm
'   Screen.MousePointer = vbDefault
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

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
'Private Sub cmdOrg_id_Click()
'On Error GoTo ErrHandle
'Dim frm As frmEMSS229
'Dim sData As String
'
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Set frm = New frmEMSS229
'   frm.gService_Type = "D"
'   frm.gAmphur_Level = "N"
'   frm.gStatus = "Y"
'
'   Load frm
'   frm.Show vbModal
'
'   If Not frm.SelectCancel Then
'      sData = frm.gORG_CODE & frm.gORG_SUBCODE
'      mskOrg_code.Text = Format_Org(sData)
'      txtOrg_name.Text = frm.gORG_NAME
'   End If
'   mLock.UnlockUI
'   If mskOrg_code.enabled Then mskOrg_code.SetFocus
'   Unload frm
'
'BEFORE_EXIT:
'   If Not frm Is Nothing Then Set frm = Nothing
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub




Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim errcode As Long
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Call CloneCGridArray(mArray, tmpArray)

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS215

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = tmpArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
BEFORE_EXIT:
   Set tmpArray = Nothing
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set tmpArray = Nothing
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

   Call MycmdSearch_Click
    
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
Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle

   If Not Validate_Data Then mArray.Clear: mGridEX.Rebind: GoTo BEFORE_EXIT
   'If Not LoadData Then mArray.Clear: mGridEX.Rebind: cmdPrint.Enabled = False: chkToFile.value = False: Frame3.Enabled = False: GoTo BEFORE_EXIT
   Call LoadData
   cmdPrint.Enabled = True
   Frame3.Enabled = True
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub



Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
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
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      txtToFile.Locked = True
      cmdToFile.Enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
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
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Set mArray = New CgrdArray
   Set mGridEX = New CGridEX
   Call InitGrid
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDohNo.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      mskDohNo.Mask = gConstMachineMask8
   End If
   
   mskOrg(0).Mask = gConstOrg
   mskOrg(1).Mask = gConstOrg
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   txtFromRentGroupCode.Enabled = False
   cmdFromRentGroupCode.Enabled = False
   txtToRentGroupCode.Enabled = False
   cmdToRentGroupCode.Enabled = False
   
   mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrg(0).Text = gUser.Org_Name
   
   cboTranStatus.Clear
   cboTranStatus.AddItem "ทั้งหมด"
   cboTranStatus.AddItem S_FLAG_O_DESC
   cboTranStatus.AddItem S_FLAG_S_DESC
   cboTranStatus.AddItem S_FLAG_C_DESC
   cboTranStatus.listindex = 0
   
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
   Set mArray = Nothing
   Set mGridEX = Nothing
   Set frmEMSS215 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridDetail, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบโอนย้าย", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอนย้าย", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับโอน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โอนย้ายจากศูนย์เครื่องจักรกล", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึงศูนย์เครื่องจักรกล", 9, jgexAlignLeft)


   m_TotalWidth = 37
      
   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth)
   
   Call mArray.init(CONST_COL_COUNT)

   Call mGridEX.InitObject(GridDetail, mArray, , False)

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData() As String, pDataReturn() As String
   Dim i As Long, lngRowCount As Long, lngColCount As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   Dim cls As clsPipeData

   Dim pSeqCount As String: Dim pDocNo As String
   Dim pTransDate As String: Dim pDohNo As String
   Dim pFromOrgCode As String: Dim pFromOrgName As String
   Dim pToOrgCode As String: Dim pToOrgName As String
   Dim pRemark As String: Dim pCauseRec As String
   
   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT
   
   ' *** Call Service ***
   If Not CallService(gSASc, "E2_SrhTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT


   'Output Data
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   lngRowCount = val(sData)

   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, CONST_SER_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_SER_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONST_SER_TRANS_DATE, "TRANS_DATE")
   Call cls.SetValue(CONST_SER_REC_DATE, "REC_DATE")
   Call cls.SetValue(CONST_SER_DOH_NO, "DOH_NO")
   Call cls.SetValue(CONST_SER_FROM_ORG_CODE, "FROM_ORG_CODE")
   Call cls.SetValue(CONST_SER_FROM_ORG_NAME, "FROM_ORG_NAME")
   Call cls.SetValue(CONST_SER_TO_ORG_CODE, "TO_ORG_CODE")
   Call cls.SetValue(CONST_SER_TO_ORG_NAME, "TO_ORG_NAME")
   Call cls.SetValue(CONST_SER_REMARK, "REMARK")
   Call cls.SetValue(CONST_SER_CAUSE_REC, "CAUSE_REC")

   
   For i = 0 To lngRowCount - 1
      'Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      
      pSeqCount = i + 1
      pDocNo = cls.GetValue(CONST_SER_DOC_NO)
      pTransDate = cls.GetValue(CONST_SER_TRANS_DATE)
      pDohNo = cls.GetValue(CONST_SER_DOH_NO)
      pFromOrgCode = cls.GetValue(CONST_SER_FROM_ORG_CODE)
      pFromOrgName = cls.GetValue(CONST_SER_FROM_ORG_NAME)
      pToOrgCode = cls.GetValue(CONST_SER_TO_ORG_CODE)
      pToOrgName = cls.GetValue(CONST_SER_TO_ORG_NAME)
      pRemark = cls.GetValue(CONST_SER_REMARK)
      pCauseRec = cls.GetValue(CONST_SER_CAUSE_REC)
    
      pData(CONST_COUNT) = i + 1
      pData(CONST_DOC_NO) = pDocNo
      pData(CONST_TRANS_DATE) = UserDateToThai(pTransDate)
      pData(CONST_REC_DATE) = ThaiDate(cls.GetValue(CONST_SER_REC_DATE))
      pData(CONST_DOH_NO) = Format_Machine(pDohNo)
      pData(CONST_FROM_ORG) = pFromOrgCode & " " & pFromOrgName
      pData(CONST_TO_ORG) = pToOrgCode & " " & pToOrgName
      mArray.Add pData
   Next i

   mGridEX.Rebind

   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function



Private Function AddVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim pRentOrgCodeFrom As String: Dim pRentOrgCodeTo As String
   Dim pRentGroupCodeFrom As String: Dim pRentGroupCodeTo As String
   Dim pTransDateFrom As String: Dim pTransDateTo As String
   Dim pBudgetEquipType As String: Dim pDohNo As String
   Dim pMfgYear As String: Dim pformat As String
   Dim pEqTypeCodeFrom As String: Dim pEqTypeCodeTo As String
   Dim Status As String
   
   AddVarData = False

   pRentOrgCodeFrom = ""
   pRentOrgCodeTo = ""
   pEqTypeCodeFrom = ""
   pEqTypeCodeTo = ""
   pRentGroupCodeFrom = ""
   pRentGroupCodeTo = ""
   pTransDateFrom = ""
   pTransDateTo = ""
   pBudgetEquipType = ""
   pDohNo = ""
   pMfgYear = ""
   pformat = ""

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      pformat = gConstMachineFormat9
   Else 'นอกเงินทุน
      pformat = gConstMachineFormat8
   End If
   
   
'   cboTranStatus.AddItem "ทัง้หมด"
'   cboTranStatus.AddItem S_FLAG_O_DESC
'   cboTranStatus.AddItem S_FLAG_S_DESC
'   cboTranStatus.AddItem S_FLAG_C_DESC
'   cboTranStatus.listindex = 0
'
   
   Select Case cboTranStatus.listindex
      Case 0: Status = ""
      Case 1: Status = "O"
      Case 2: Status = "S"
      Case 3: Status = "C"
   End Select
   
   
   

   pBudgetEquipType = gCurrBudgetEquipType
   If Trim$(mskOrg(0).Text) <> gConstOrgFormat Then pRentOrgCodeFrom = Format_Org(Trim$(mskOrg(0).Text), False)
   If Trim$(mskOrg(1).Text) <> gConstOrgFormat Then pRentOrgCodeTo = Format_Org(Trim$(mskOrg(1).Text), False)
   If Trim$(txtFromEqTypeCode.Text) <> "" Then pEqTypeCodeFrom = Trim$(txtFromEqTypeCode.Text)
   If Trim$(txtToEqTypeCode.Text) <> "" Then pEqTypeCodeTo = Trim$(txtToEqTypeCode.Text)
   If Trim$(txtFromRentGroupCode.Text) <> "" Then pRentGroupCodeFrom = Trim$(txtFromRentGroupCode.Text)
   If Trim$(txtToRentGroupCode.Text) <> "" Then pRentGroupCodeTo = Trim$(txtToRentGroupCode.Text)
   If Trim$(mskDohNo.Text) <> pformat Then pDohNo = Format_Machine(Trim$(mskDohNo.Text), False)
   If Trim$(txtMfgYear.Text) <> "" Then pMfgYear = Trim$(txtMfgYear.Text)
   If Trim$(mskDate(0).Text) <> gConstMskDate Then pTransDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
   If Trim$(mskDate(1).Text) <> gConstMskDate Then pTransDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
   
   pRentOrgCodeFrom = Replace(pRentOrgCodeFrom, "_", "")
   pRentOrgCodeTo = Replace(pRentOrgCodeTo, "_", "")
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Trim$(pBudgetEquipType) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", pBudgetEquipType) Then GoTo BEFORE_EXIT
   End If

   If Trim$(pRentOrgCodeFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F_RENT_ORG_CODE", pRentOrgCodeFrom) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pRentOrgCodeTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "T_RENT_ORG_CODE", pRentOrgCodeTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "TRANS_STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F_RENT_ORG_CODE_TO", Replace(Format_Org(Trim$(mskOrg(2).Text), False), "_", "")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "T_RENT_ORG_CODE_TO", Replace(Format_Org(Trim$(mskOrg(3).Text), False), "_", "")) Then GoTo BEFORE_EXIT
   
   If Trim$(pEqTypeCodeFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FR", pEqTypeCodeFrom) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pEqTypeCodeTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", pEqTypeCodeTo) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(pRentGroupCodeFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F_RENT_GROUP_CODE", pRentGroupCodeFrom) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pRentGroupCodeTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "T_RENT_GROUP_CODE", pRentGroupCodeTo) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(pDohNo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", pDohNo) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pMfgYear) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MFG_YEAR", pMfgYear) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(pTransDateFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TRANS_DATE_FROM", pTransDateFrom) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pTransDateTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TRANS_DATE_TO", pTransDateTo) Then GoTo BEFORE_EXIT
   End If
   
   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function


Private Function Validate_Data() As Boolean
Dim sOrgCode As String, sOrgSubCode As String
On Error GoTo ErrHandle
   Dim sFormat As String

   Validate_Data = False
   
   Dim ToRentTemp As String
   Dim isFromSetFocus As Boolean

   
   ToRentTemp = ""

'###################### COPY ORGFROM -> ORGTO ######################

   If Trim$(mskOrg(1).Text) = gConstOrgFormat Then
      mskOrg(1).Text = Trim$(mskOrg(0).Text)
   End If
 
'############ BACK UP RENTGROUP CODE & COPY EQTYPECODE #############
  
   If Trim$(txtToEqTypeCode.Text) = "" Then
      If Trim$(txtToRentGroupCode.Text) <> "" Then
         ToRentTemp = Trim$(txtToRentGroupCode.Text)
      End If
      txtToEqTypeCode.Text = Trim$(txtFromEqTypeCode.Text)
   End If

'################ PASTH RENTGROUP IF BACKUP AVAIVAL ################

   If Trim$(txtToRentGroupCode.Text) = "" Then
      If ToRentTemp <> "" Then
         txtToRentGroupCode.Text = ToRentTemp
      Else
         txtToRentGroupCode.Text = Trim$(txtFromRentGroupCode.Text)
      End If
   End If

'################## END OF TRANSPORTATION DATA #####################
   
   If Trim$(mskOrg(0).Text) = gConstOrgFormat And Trim$(mskOrg(1).Text) = gConstOrgFormat And _
      Trim$(mskOrg(2).Text) = gConstOrgFormat And Trim$(mskOrg(3).Text) = gConstOrgFormat And _
      Trim$(txtFromEqTypeCode.Text) = "" And Trim$(txtToEqTypeCode.Text) = "" And _
      Trim$(txtFromRentGroupCode.Text) = "" And Trim$(txtToRentGroupCode.Text) = "" And _
      Trim$(mskDohNo.Text) = sFormat And Trim$(txtMfgYear.Text) = "" And _
      Trim$(mskDate(0).Text) = gConstMskDate And Trim$(mskDate(1).Text) = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrg(0).Enabled Then mskOrg(0).SetFocus
      GoTo BEFORE_EXIT
    End If
   

   
   If Not Global_Validate_OrgCode_FromTo(mskOrg(0), mskOrg(1), txtOrg(0), txtOrg(1), False, isFromSetFocus, "ศูนย์ฯผู้โอน", "ศูนย์ฯผู้โอน (ถึง)") Then
      mLock.UnlockUI
      If isFromSetFocus Then
         If mskOrg(0).Enabled Then mskOrg(0).SetFocus
      Else
         If mskOrg(1).Enabled Then mskOrg(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   
   If Not Global_Validate_OrgCode_FromTo(mskOrg(2), mskOrg(3), txtOrg(2), txtOrg(3), False, isFromSetFocus, "ศูนย์ฯผู้รับ", "ศูนย์ฯผู้รับ (ถึง)") Then
      mLock.UnlockUI
      If isFromSetFocus Then
         If mskOrg(2).Enabled Then mskOrg(0).SetFocus
      Else
         If mskOrg(3).Enabled Then mskOrg(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   '-------------EQ_TYPE------------

   If Trim$(txtFromEqTypeCode.Text) = "" And Trim$(txtToEqTypeCode.Text) <> "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeFrom.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Trim$(txtFromEqTypeCode.Text) <> "" Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      If Trim$(txtToEqTypeCode.Text) <> "" Then
         If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      End If
   End If
   
   '-------------RENT_GROUP------------
   
   If Trim$(txtFromRentGroupCode.Text) = "" And Trim$(txtToRentGroupCode.Text) <> "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFrRentGroup.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Trim$(txtFromRentGroupCode.Text) <> "" Then
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then GoTo BEFORE_EXIT
      If Trim$(txtToRentGroupCode.Text) <> "" Then
         If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_2) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(mskDate(0).Text) <> gConstMskDate Then
      If Not Validate_Date(mskDate(0), False, , lblTransDateFr.Caption, , False) Then
         mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(mskDate(1).Text) <> gConstMskDate Then
      If Not Validate_Date(mskDate(1), False, , lblTransDateFr.Caption & "(" & lblTransDateTo.Caption & ")", , False) Then
         mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(mskDate(0).Text) = gConstMskDate And Trim$(mskDate(1).Text) <> gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTransDateFr.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
      
   If Not CheckPartTypeFromTo(txtFromEqTypeCode.Text, txtToEqTypeCode.Text, "รหัสเครื่องจักรกลจาก", "รหัสเครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckPartTypeFromTo(txtFromRentGroupCode.Text, txtToRentGroupCode.Text, "กลุ่มเครื่องจักรกลจาก", "กลุ่มเครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่โอนย้ายจาก", "ถึง") Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If


   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


' ********************************* RENT_ORG *****************************
Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg(Index).Text = ""
  ' mORG_ID = ""
   mArray.Clear
   mGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim pOrgID As String
Dim pOrgCode As String
Dim pOrgSubCode As String
Dim pOrgName As String

Dim sSERVICE_OPTION As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrg(Index).Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg(Index), , "หน่วยงานต้นสังกัด") Then mLock.UnlockUI: If mskOrg(Index).Enabled Then mskOrg(Index).SetFocus: GoTo BEFORE_EXIT
      'If chkOrg_int = Check_True Then sSERVICE_OPTION = "I" Else sSERVICE_OPTION = "E"
      sSERVICE_OPTION = "I"
      
      If Not modLookup.getOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskOrg(Index)) Then GoTo BEFORE_EXIT
    
      mskOrg(Index).Text = pOrgCode & "-" & pOrgSubCode
      txtOrg(Index).Text = pOrgName

   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Sub cmdOrg_Click(Index As Integer)

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call LoadDataOrgList(mskOrg(Index), txtOrg(Index))
   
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

Private Sub LoadDataOrgList(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle
Dim frm As frmEMSS138
Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      txt.Text = Format_Org(sData)
      txtName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   txt.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrgList")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrgList", gErrhandler.LastErrMsg
End Sub








' *********************************** EQ_TYPE **********************************
Private Sub txtFromEqTypeCode_Change()
On Error GoTo ErrHandle

   txtFromEqTypeName.Text = ""
   txtFromRentGroupCode.Text = ""
   txtFromRentGroupName.Text = ""
   txtToRentGroupCode.Text = ""
   txtToRentGroupName.Text = ""
   If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(False)
   Else
      Call validateTextBoxRenderGroup(True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFromEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtFromEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub validateTextBoxRenderGroup(ByVal sFlagRender As Boolean)
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
   
   If sFlagRender Then
      If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtToEqTypeCode.Text) <> "" Then
         txtFromRentGroupCode.Text = ""
         txtFromRentGroupName.Text = ""
         txtToRentGroupCode.Text = ""
         txtToRentGroupName.Text = ""
         txtFromRentGroupCode.Enabled = False
         cmdFromRentGroupCode.Enabled = False
         txtToRentGroupCode.Enabled = False
         cmdToRentGroupCode.Enabled = False
      Else
         txtFromRentGroupCode.Enabled = True
         cmdFromRentGroupCode.Enabled = True
         txtToRentGroupCode.Enabled = True
         cmdToRentGroupCode.Enabled = True
      End If
      If Trim$(txtFromEqTypeCode.Text) = "" Then
         txtFromRentGroupCode.Enabled = False
         cmdFromRentGroupCode.Enabled = False
         txtToRentGroupCode.Enabled = False
         cmdToRentGroupCode.Enabled = False
      End If
   Else
      txtFromRentGroupCode.Enabled = True
      cmdFromRentGroupCode.Enabled = True
      txtToRentGroupCode.Enabled = True
      cmdToRentGroupCode.Enabled = True
   End If
   
BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "validateTextBoxRenderGroup")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtFromEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtFromEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT

      If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
         Call validateTextBoxRenderGroup(False)
      Else
         Call validateTextBoxRenderGroup(True)
      End If

   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqTypeCode(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle

   ValidateEqTypeCode = False

   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then

      If txtFromEqTypeCode.Locked = True Then ValidateEqTypeCode = True: GoTo BEFORE_EXIT
   
      If Trim$(txtFromEqTypeCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeFrom.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtFromEqTypeCode.Text) Or Len(Trim$(txtFromEqTypeCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEqTypeFrom.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then
         mLock.UnlockUI
         If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      If txtToEqTypeCode.Locked = True Then ValidateEqTypeCode = True: GoTo BEFORE_EXIT
   
      If Trim$(txtToEqTypeCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeTo.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtToEqTypeCode.Text) Or Len(Trim$(txtToEqTypeCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEqTypeTo.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then
         mLock.UnlockUI
         If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   End If
   
   ValidateEqTypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqTypeCode", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEqTypeCode(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

   LoadDataEqTypeCode = False
   
   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
      sID = Trim$(txtFromEqTypeCode.Text)
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      sID = Trim$(txtToEqTypeCode.Text)
   End If
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblEqTypeFrom.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
      txtFromEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      txtToEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   End If
   
   LoadDataEqTypeCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEqTypeCode", gErrhandler.LastErrMsg
End Function

Private Sub txtToEqTypeCode_Change()
On Error GoTo ErrHandle
   
   txtToEqTypeName.Text = ""
   
   If Trim$(txtToEqTypeCode.Text) <> "" Then
      If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
         Call validateTextBoxRenderGroup(False)
      Else
         Call validateTextBoxRenderGroup(True)
      End If
   Else
      Call validateTextBoxRenderGroup(True)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtToEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtToEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      If Trim$(txtToEqTypeCode.Text) <> "" Then
         If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
            Call validateTextBoxRenderGroup(False)
         Else
            Call validateTextBoxRenderGroup(True)
         End If
      Else
         Call validateTextBoxRenderGroup(True)
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFromEqTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtFromEqTypeCode.Text = frm.gId
         txtFromEqTypeName.Text = frm.gDesc
         txtFromRentGroupCode.Text = ""
         txtFromRentGroupName.Text = ""
         
      If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
         Call validateTextBoxRenderGroup(False)
      Else
         Call validateTextBoxRenderGroup(True)
      End If
         
      End If
   End If
   mLock.UnlockUI: If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromEqTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToEqTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtToEqTypeCode.Text = frm.gId
         txtToEqTypeName.Text = frm.gDesc
         txtToRentGroupCode.Text = ""
         txtToRentGroupName.Text = ""
         
         If Trim$(txtToEqTypeCode.Text) <> "" Then
            If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
               Call validateTextBoxRenderGroup(False)
            Else
               Call validateTextBoxRenderGroup(True)
            End If
         Else
            Call validateTextBoxRenderGroup(True)
         End If
      End If
   End If
   mLock.UnlockUI: If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToEqTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub








' ************************************ RENT_GROUP *********************************
Private Sub txtFromRentGroupCode_Change()
On Error GoTo ErrHandle

   txtFromRentGroupName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtFromRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtFromRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtFromRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtFromRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   'If iMode.Mode = Add Or iMode.Mode = edit Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then Call ClearField_NonClear_EqTypeCode(CONST_MODE_EQ_TYPE_CODE_1):   GoTo BEFORE_EXIT
      If Not CheckKeyDown_Permission(cmdFromRentGroupCode.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then Call ClearField_NonClear_Rentgroup(CONST_MODE_RENT_GROUP_CODE_1):    GoTo BEFORE_EXIT
      
      'iMode.Mode = Ready
      'Call SetButton(iMode.Mode)
      'Call SetMode(Me, iMode.Mode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateRentGroup(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle

   ValidateRentGroup = False
   
   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Or pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
   
   If Trim$(txtFromRentGroupCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFrRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtFromRentGroupCode.Text) Or Len(Trim$(txtFromRentGroupCode.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblFrRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
   
      If Trim$(txtToRentGroupCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblToRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToRentGroupCode.Enabled Then txtToRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtToRentGroupCode.Text) Or Len(Trim$(txtToRentGroupCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblToRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToRentGroupCode.Enabled Then txtToRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If


   End If

   If Not LoadDataRentGroup(pMode) Then GoTo BEFORE_EXIT

   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   Err.Raise gErrhandler.LastErrNo, "ValidateRentGroup", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRentGroup(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sEqTypeCode As String
Dim sRentGroupCode As String
Dim sStatus As String
Dim sOk As String
Dim lngRowCount As Long, lngColCount As Long

Dim i As Long

   LoadDataRentGroup = False

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      sEqTypeCode = Trim$(txtFromEqTypeCode.Text)
      sRentGroupCode = Trim$(txtFromRentGroupCode.Text)
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
      sEqTypeCode = Trim$(txtFromEqTypeCode.Text)
      sRentGroupCode = Trim$(txtToRentGroupCode.Text)
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
      sEqTypeCode = Trim$(txtFromEqTypeCode.Text)
      sRentGroupCode = Trim$(txtToRentGroupCode.Text)
   End If

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRentGroupCode) Then GoTo BEFORE_EXIT
   
   'Call Service
   If Not CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblFrRentGroup.Caption) Then GoTo BEFORE_EXIT

   'Output Data

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      'txtFromRentGroupCode.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_CODE")
      txtFromRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Or pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
      'txtToRentGroupCode.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_CODE")
      txtToRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   End If
   
   '*********************************************************************************************
   
'    'Check data
'    If Not SASDShow_Return_Get(gSaSc, rcode) Then
'        mArray.Clear
'        mGridEX.Rebind
'       GoTo BEFORE_EXIT
'    End If
'
'   'Output Data
'   lngRowCount = SASDGetValue(gSaSc, rcode, ROW_COUNT)
'   lngColCount = SASDGetValue(gSaSc, rcode, COL_COUNT)
'   ReDim pDataReturn(lngColCount - 1) As String
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
'   mArray.Clear
'   mGridEX.Rebind
'
'   For i = 1 To lngRowCount - 1
'      Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
'
'      pData(CONST_DRV_POS_CODE) = pDataReturn(0)
'      pData(CONST_DRV_POS_NAME) = pDataReturn(1)
'
'      mArray.Add pData
'   Next i
'
'   mGridEX.Rebind
   
   '**********************************************************************************************
   
   LoadDataRentGroup = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRentGroup")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRentGroup", gErrhandler.LastErrMsg
End Function




Private Sub txtToRentGroupCode_Change()
On Error GoTo ErrHandle

   txtToRentGroupName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtToRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtToRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   'If iMode.Mode = Add Or iMode.Mode = edit Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
 '     If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_3) Then GoTo BEFORE_EXIT
'      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then Call ClearField_NonClear_EqTypeCode(CONST_MODE_EQ_TYPE_CODE_2):   GoTo BEFORE_EXIT
'      If Not CheckKeyDown_Permission(cmdFromRentGroupCode.tag, KeyCode) Then GoTo BEFORE_EXIT
'      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_2) Then Call ClearField_NonClear_RentGroup(CONST_MODE_RENT_GROUP_CODE_2):    GoTo BEFORE_EXIT
  '    iMode.Mode = Ready
      'Call SetButton(iMode.Mode)
 '     Call SetMode(Me, iMode.Mode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFromRentGroupCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call RentGroupSearch(CONST_MODE_RENT_GROUP_CODE_1)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromRentGroupCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToRentGroupCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call RentGroupSearch(CONST_MODE_RENT_GROUP_CODE_2)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToRentGroupCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub RentGroupSearch(ByVal pMode As String)
On Error GoTo ErrHandle
Dim frm As frmEMSS228
Dim sData As String
   
   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
   
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      
      Set frm = New frmEMSS228
      frm.EQ_TYPE_CODE = Trim$(txtFromEqTypeCode.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.Show vbModal
         If Not frm.SelectCancel Then
            txtFromRentGroupCode.Text = frm.RENT_GROUP_CODE
            txtFromRentGroupName.Text = frm.RENT_GROUP_NAME
           'If Not ValidateRentGroup(CONST_MODE_EQ_TYPE_CODE_1) Then Call ClearField_NonClear_RentGroup(CONST_MODE_EQ_TYPE_CODE_1): GoTo BEFORE_EXIT
           ' iMode.Mode = Ready
            'Call SetButton(iMode.Mode)
           ' Call SetMode(Me, iMode.Mode)
         End If
      End If
      mLock.UnlockUI: If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
   
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
   
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      
      Set frm = New frmEMSS228
      frm.EQ_TYPE_CODE = Trim$(txtFromEqTypeCode.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.Show vbModal
         If Not frm.SelectCancel Then
            txtToRentGroupCode.Text = frm.RENT_GROUP_CODE
            txtToRentGroupName.Text = frm.RENT_GROUP_NAME
           ' If Not ValidateRentGroup(CONST_MODE_EQ_TYPE_CODE_2) Then Call ClearField_NonClear_RentGroup(CONST_MODE_EQ_TYPE_CODE_2): GoTo BEFORE_EXIT
            'iMode.Mode = Ready
            'Call SetButton(iMode.Mode)
            'Call SetMode(Me, iMode.Mode)
         End If
      End If
      mLock.UnlockUI: If txtToRentGroupCode.Enabled Then txtToRentGroupCode.SetFocus
   
   End If
   
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RentGroupSearch")
   Err.Raise gErrhandler.LastErrNo, "RentGroupSearch", gErrhandler.LastErrMsg
End Sub



Private Sub ClearField_NonClear_EqTypeCode(ByVal pMode As String)
On Error GoTo ErrHandle
Dim obj As control

'   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
'
'      For Each obj In Me
'         If (TypeOf obj Is SmartTextBox) Then
'            If obj.Name <> txtFromEqTypeCode.Name Then
'               obj.Text = ""
'            End If
'         End If
'         If (TypeOf obj Is ComboBox) Then
'            obj.listindex = -1
'            obj.Text = ""
'         End If
'         If (TypeOf obj Is CheckBox) Then
'            obj.value = False
'         End If
'      Next obj
'      If Not mFromLoad Then mLock.UnlockUI: If txtFromEqTypeCode.enabled Then txtFromEqTypeCode.SetFocus
'
'   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
'      For Each obj In Me
'         If (TypeOf obj Is SmartTextBox) Then
'            If obj.Name <> txtToEqTypeCode.Name Then
'               obj.Text = ""
'            End If
'         End If
'         If (TypeOf obj Is ComboBox) Then
'            obj.listindex = -1
'            obj.Text = ""
'         End If
'         If (TypeOf obj Is CheckBox) Then
'            obj.value = False
'         End If
'      Next obj
'      If Not mFromLoad Then mLock.UnlockUI: If txtToEqTypeCode.enabled Then txtToEqTypeCode.SetFocus
'
'   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_EqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_EqTypeCode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_NonClear_Rentgroup(ByVal pMode As String)
On Error GoTo ErrHandle
Dim obj As control

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtFromEqTypeCode.Name Then
               If obj.Name <> txtFromEqTypeName.Name Then
                  If obj.Name <> txtFromRentGroupCode.Name Then
                     obj.Text = ""
                  End If
               End If
            End If
         End If
         If (TypeOf obj Is ComboBox) Then
            obj.listindex = -1
            obj.Text = ""
         End If
         If (TypeOf obj Is CheckBox) Then
            obj.value = False
         End If
      Next obj
     ' If Not mFromLoad Then mLock.UnlockUI: If txtFromRentGroupCode.enabled Then txtFromRentGroupCode(0).SetFocus

   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtToEqTypeCode.Name Then
               If obj.Name <> txtToEqTypeName.Name Then
                  If obj.Name <> txtToRentGroupCode.Name Then
                     obj.Text = ""
                  End If
               End If
            End If
         End If
         If (TypeOf obj Is ComboBox) Then
            obj.listindex = -1
            obj.Text = ""
         End If
         If (TypeOf obj Is CheckBox) Then
            obj.value = False
         End If
      Next obj
     ' If Not mFromLoad Then mLock.UnlockUI: If txtToRentGroupCode.enabled Then txtToRentGroupCode(1).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_Rentgroup")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_Rentgroup", gErrhandler.LastErrMsg
End Sub







' ****************** DOH_NO *****************
Private Sub mskDohNo_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   mDOH_ID = ""
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDohNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDohNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDohNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mskDohNo.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not GetDataintomskDohNo Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function GetDataintomskDohNo() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim sDOH_ID As String

   GetDataintomskDohNo = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If

   If mskDohNo.Text = sFormat Then
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   If Not LoadDataMskDoh_id(mskDohNo, lblDohNo.Caption, sDOH_ID) Then
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   mDOH_ID = Trim$(sDOH_ID)

   GetDataintomskDohNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataintomskDohNo")
   Err.Raise gErrhandler.LastErrNo, "GetDataintomskDohNo", gErrhandler.LastErrMsg
End Function

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then Unload frm: GoTo BEFORE_EXIT
      mDohNo = frm.DOH_NO
      mskDohNo.Text = mDohNo
      
      If Not GetDataintomskDohNo Then GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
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

Private Function ValidateData_Doh() As Boolean
On Error GoTo ErrHandle

   ValidateData_Doh = False

   If Not Validate_MskMachine(mskDohNo, True, lblDohNo.Caption) Then
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData_Doh = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Doh")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Doh", gErrhandler.LastErrMsg
End Function
