VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS271 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8070
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12270
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8070
   ScaleWidth      =   12270
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExportFile 
      Caption         =   "นำลง File"
      Height          =   375
      Left            =   0
      TabIndex        =   30
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame s 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2820
      Left            =   0
      TabIndex        =   35
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdMake_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2700
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   1740
         Width           =   315
      End
      Begin VB.CheckBox chkRentTypeY 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายปี"
         Height          =   285
         Left            =   3060
         TabIndex        =   23
         Top             =   2475
         Width           =   765
      End
      Begin EMS.SmartTextBox txtToRentGroupCode 
         Height          =   315
         Left            =   6030
         TabIndex        =   13
         Top             =   1380
         Width           =   630
         _ExtentX        =   1111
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
         Left            =   2025
         TabIndex        =   11
         Top             =   1380
         Width           =   630
         _ExtentX        =   1111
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3150
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   315
         Width           =   315
      End
      Begin VB.ComboBox cboRateDoh 
         Height          =   315
         ItemData        =   "frmEMSS271.frx":0000
         Left            =   6720
         List            =   "frmEMSS271.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   2115
         Width           =   1155
      End
      Begin VB.CheckBox chkRentTypeA 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทั้งหมด"
         Height          =   285
         Left            =   2040
         TabIndex        =   22
         Top             =   2475
         Width           =   870
      End
      Begin VB.CommandButton cmdToEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   6705
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1020
         Width           =   315
      End
      Begin VB.CommandButton cmdFromEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2700
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1020
         Width           =   315
      End
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   1
         Left            =   7065
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   660
         Width           =   2670
         _ExtentX        =   4710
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
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   0
         Left            =   3060
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   660
         Width           =   2625
         _ExtentX        =   4630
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
      Begin VB.CheckBox chkRentTypeM 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายเดือน"
         Height          =   285
         Left            =   3945
         TabIndex        =   24
         Top             =   2475
         Width           =   1005
      End
      Begin VB.CheckBox chkRentTypeW 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายสัปดาห์"
         Height          =   285
         Left            =   5100
         TabIndex        =   25
         Top             =   2475
         Width           =   1140
      End
      Begin VB.CheckBox chkRentTypeD 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายวัน"
         Height          =   285
         Left            =   6360
         TabIndex        =   26
         Top             =   2475
         Width           =   810
      End
      Begin VB.CheckBox chkRentTypeH 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายชั่วโมง"
         Height          =   285
         Left            =   7320
         TabIndex        =   27
         Top             =   2475
         Width           =   1095
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10035
         TabIndex        =   29
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10035
         TabIndex        =   28
         Top             =   300
         Width           =   1335
      End
      Begin VB.CommandButton cmdFromRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2700
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1380
         Width           =   315
      End
      Begin VB.CommandButton cmdDohNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3380
         Style           =   1  'Graphical
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   2100
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2700
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   6705
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin VB.CommandButton cmdToRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   6705
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1380
         Width           =   315
      End
      Begin EMS.SmartTextBox txtToRentGroupName 
         Height          =   315
         Left            =   7065
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   1380
         Width           =   2670
         _ExtentX        =   4710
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
         Left            =   3060
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   1380
         Width           =   2640
         _ExtentX        =   4657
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
      Begin MSMask.MaskEdBox mskDohNo 
         Height          =   285
         Left            =   2025
         TabIndex        =   18
         Top             =   2115
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   0
         Left            =   2025
         TabIndex        =   3
         Top             =   660
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   1
         Left            =   6030
         TabIndex        =   5
         Top             =   660
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtFromEqTypeCode 
         Height          =   315
         Left            =   2025
         TabIndex        =   7
         Top             =   1020
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   556
         Alignment       =   2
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
         ForceKey        =   -1  'True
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
      Begin EMS.SmartTextBox txtFromEqTypeName 
         Height          =   315
         Left            =   3060
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   1020
         Width           =   2625
         _ExtentX        =   4630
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
      Begin EMS.SmartTextBox txtToEqTypeCode 
         Height          =   315
         Left            =   6030
         TabIndex        =   9
         Top             =   1020
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   556
         Alignment       =   2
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
         ForceKey        =   -1  'True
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
      Begin EMS.SmartTextBox txtToEqTypeName 
         Height          =   315
         Left            =   7065
         TabIndex        =   49
         TabStop         =   0   'False
         Top             =   1020
         Width           =   2670
         _ExtentX        =   4710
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
         Left            =   2025
         TabIndex        =   1
         Top             =   315
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEqYear 
         Height          =   315
         Left            =   5040
         TabIndex        =   20
         Top             =   2100
         Width           =   645
         _ExtentX        =   1138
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
      Begin EMS.SmartTextBox txtMake_id 
         Height          =   315
         Left            =   2025
         TabIndex        =   15
         Top             =   1740
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtMake_name 
         Height          =   315
         Left            =   3060
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   1740
         Width           =   2640
         _ExtentX        =   4657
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
      Begin EMS.SmartTextBox txtModel 
         Height          =   315
         Left            =   6030
         TabIndex        =   17
         Top             =   1740
         Width           =   3705
         _ExtentX        =   6535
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
      Begin VB.Label lblModel 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รุ่น"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5775
         TabIndex        =   56
         Top             =   1770
         Width           =   255
      End
      Begin VB.Label lblMake 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยี่ห้อเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   660
         TabIndex        =   55
         Top             =   1770
         Width           =   1275
      End
      Begin VB.Label lblEqYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี ค.ศ.ที่ผลิต"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3900
         TabIndex        =   53
         Top             =   2115
         Width           =   1110
      End
      Begin VB.Label lblRateRentDate 
         AutoSize        =   -1  'True
         BackColor       =   &H80000014&
         Caption         =   "อัตราค่าเช่า ณ วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   630
         TabIndex        =   52
         Top             =   315
         Width           =   1335
      End
      Begin VB.Label lblRateDoh 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสค่าเช่า"
         Height          =   195
         Left            =   5940
         TabIndex        =   51
         Top             =   2145
         Width           =   720
      End
      Begin VB.Label lblEqTypeTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5805
         TabIndex        =   50
         Top             =   1020
         Width           =   165
      End
      Begin VB.Label lblEqTypeFrom 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   47
         Top             =   1020
         Width           =   1785
      End
      Begin VB.Label lblRentType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทค่าเช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   990
         TabIndex        =   44
         Top             =   2475
         Width           =   990
      End
      Begin VB.Label lblFrRentGroup 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   645
         TabIndex        =   42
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
         Left            =   5805
         TabIndex        =   41
         Top             =   1410
         Width           =   165
      End
      Begin VB.Label lblDohNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   375
         TabIndex        =   40
         Top             =   2115
         Width           =   1605
      End
      Begin VB.Label lblFrRentOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   210
         TabIndex        =   39
         Top             =   660
         Width           =   1755
      End
      Begin VB.Label lblToRentOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5805
         TabIndex        =   38
         Top             =   690
         Width           =   165
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   34
      Top             =   6615
      Width           =   1335
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1380
      TabIndex        =   0
      Top             =   6510
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   375
         Left            =   5430
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   31
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   32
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
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7560
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3630
      Left            =   0
      TabIndex        =   43
      Top             =   2835
      Width           =   11670
      _ExtentX        =   20585
      _ExtentY        =   6403
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      TabKeyBehavior  =   1
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ItemCount       =   1
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS271.frx":0004
      FormatStyle(2)  =   "frmEMSS271.frx":0160
      FormatStyle(3)  =   "frmEMSS271.frx":0210
      FormatStyle(4)  =   "frmEMSS271.frx":02C4
      FormatStyle(5)  =   "frmEMSS271.frx":039C
      FormatStyle(6)  =   "frmEMSS271.frx":0454
      FormatStyle(7)  =   "frmEMSS271.frx":0534
      ImageCount      =   0
      PrinterProperties=   "frmEMSS271.frx":0554
   End
End
Attribute VB_Name = "frmEMSS271"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS271"
Private Const SCREEN_ID = "EMSS271"
Private Const TITLE_NAME = "สืบค้นอัตราค่าเช่า ตามวันที่ระบุ"

Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private mOrgId(2) As String
Private mDohNo As String
Private mRateDoh As String

Private mRentTypeY As String
Private mRentTypeA As String 'ประเภทค่าเช่า ทั้งหมด
Private mRentTypeM As String 'ประเภทค่าเช่า รายเดือน
Private mRentTypeW As String 'ประเภทค่าเช่า รายสัปดาห์
Private mRentTypeD As String 'ประเภทค่าเช่า รายวัน
Private mRentTypeH As String 'ประเภทค่าเช่า รายชั่วโมง

Private Const CONST_RENT_TYPE_CODE_A = "A"
Private Const CONST_RENT_TYPE_CODE_Y = "A"
Private Const CONST_RENT_TYPE_CODE_M = "M"
Private Const CONST_RENT_TYPE_CODE_W = "W"
Private Const CONST_RENT_TYPE_CODE_D = "D"
Private Const CONST_RENT_TYPE_CODE_H = "H"

Private Const CONST_RATE_DOH_I = "I" ' ในกรม
Private Const CONST_RATE_DOH_O = "O" ' นอกกรม

Private Const CONST_MODE_EQ_TYPE_CODE_1 = "1"
Private Const CONST_MODE_EQ_TYPE_CODE_2 = "2"
Private Const CONST_MODE_RENT_GROUP_CODE_1 = "1"
Private Const CONST_MODE_RENT_GROUP_CODE_2 = "2"
Private Const CONST_MODE_RENT_GROUP_CODE_3 = "3"


Private Const CONST_COL_COUNT = 15
Private Const CONST_ORG_CODE = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_RENT_GROUP_CODE = 2
Private Const CONST_RENT_GROUP_NAME = 3
Private Const CONST_DOH_NO = 4
Private Const CONST_EQ_MAKE = 5
Private Const CONST_EQ_MODEL = 6
Private Const CONST_MFG_YEAR = 7
'Private Const CONST_RATE_DOH = 8
Private Const CONST_RENT_TYPE = 8
Private Const CONST_RATE_TYPE = 9
Private Const CONST_RATE_DOC_NO = 10
Private Const CONST_STEP_NO = 11
Private Const CONST_RATE_AMT = 12
Private Const CONST_RATE_DOH_IN = 13
Private Const CONST_RATE_DOH_OUT = 14


Private ColumnName(CONST_COL_COUNT) As String

'================================== Sub Program ==================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle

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

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, DescAdderss As SmartTextBox) As Boolean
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
If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If Val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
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
DescAdderss.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim i As Long
Dim pTmpDesc As String

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray


   Call Grid_Init_Default(grdData, False, True, True)

   i = 0

   pTmpDesc = "รหัสศูนย์ฯ ต้นสังกัด"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignCenter)
   i = i + 1
   
   pTmpDesc = "ชื่อศูนย์เครื่องจักรกลต้นสังกัด"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "รหัสกลุ่มเครื่องจักรกล"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignCenter)
   i = i + 1
   
   pTmpDesc = "ชื่อกลุ่มเครื่องจักรกล"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 4, jgexAlignLeft)
   i = i + 1

   pTmpDesc = "หมายเลขเครื่องจักรกล"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignCenter)
   i = i + 1
   
   pTmpDesc = "ยี่ห้อเครื่องจักรกล"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 2, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "รุ่นเครื่องจักรกล"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 2, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "ปี ค.ศ. ที่ผลิต"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignCenter)
   i = i + 1
      
   pTmpDesc = "ประเภทค่าเช่า"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "ประเภทบัญชีอัตราค่าเช่า"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignLeft)
   i = i + 1


   pTmpDesc = "เลขที่หนังสืออนุมัติ"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 1, jgexAlignLeft)
   i = i + 1
   
   
   pTmpDesc = "ขั้นที่"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 1, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "อัตราค่าเช่า"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 1, jgexAlignRight)
   i = i + 1

   pTmpDesc = "ในกรม"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignCenter)
   i = i + 1

   pTmpDesc = "นอกกรม"
   ColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 3, jgexAlignCenter)
   i = i + 1

   m_TotalWidth = 34
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   
   Call mCArray.init(CONST_COL_COUNT)
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

'   mCGridEX.ColumnFormat(CONST_EN_TYPE_NAME + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_REMARK + 1) = cfNone

   grdData.Columns(1).Width = 1500
   grdData.Columns(2).Width = 3060
   grdData.Columns(3).Width = 1600
   grdData.Columns(4).Width = 2655
   grdData.Columns(5).Width = 1905
   grdData.Columns(6).Width = 1365
   grdData.Columns(7).Width = 1305
   grdData.Columns(8).Width = 1140
   grdData.Columns(9).Width = 1350
   grdData.Columns(10).Width = 2160

   grdData.Columns(11).Width = 1920
   grdData.Columns(12).Width = 555
   grdData.Columns(13).Width = 1425
   grdData.Columns(14).Width = 1005
   grdData.Columns(15).Width = 1005



   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function OnChkAll() As String
On Error GoTo ErrHandle
   
   If Val(chkRentTypeY.value) <> 0 And Val(chkRentTypeM.value) <> 0 And Val(chkRentTypeW.value) <> 0 And _
      Val(chkRentTypeD.value) <> 0 And Val(chkRentTypeH.value) <> 0 Then
      OnChkAll = vbChecked
   Else
      OnChkAll = vbUnchecked
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnChkAll")
   Err.Raise gErrhandler.LastErrNo, "OnChkAll", gErrhandler.LastErrMsg
End Function

Private Sub cboRateDoh_Click()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRateDoh_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRentTypeA_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim Val As String

   If chkRentTypeA.value = Checked Then
      mRentTypeA = CONST_RENT_TYPE_CODE_A
   Else
      mRentTypeA = ""
   End If
   chkRentTypeY.value = chkRentTypeA.value
   chkRentTypeM.value = chkRentTypeA.value
   chkRentTypeW.value = chkRentTypeA.value
   chkRentTypeD.value = chkRentTypeA.value
   chkRentTypeH.value = chkRentTypeA.value
   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRentTypeA_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub chkRentTypeM_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkRentTypeM.value = Checked Then
      mRentTypeM = CONST_RENT_TYPE_CODE_M
   Else
      mRentTypeM = ""
   End If
   chkRentTypeA.value = OnChkAll
   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRentTypeM_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRentTypeW_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkRentTypeW.value = Checked Then
      mRentTypeW = CONST_RENT_TYPE_CODE_W
   Else
      mRentTypeW = ""
   End If
   chkRentTypeA.value = OnChkAll
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRentTypeW_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRentTypeD_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkRentTypeD.value = Checked Then
      mRentTypeD = CONST_RENT_TYPE_CODE_D
   Else
      mRentTypeD = ""
   End If

   chkRentTypeA.value = OnChkAll
   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRentTypeD_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRentTypeH_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkRentTypeH.value = Checked Then
      mRentTypeH = CONST_RENT_TYPE_CODE_H
   Else
      mRentTypeH = ""
   End If

   chkRentTypeA.value = OnChkAll
   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRentTypeH_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRentTypeY_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkRentTypeY.value = Checked Then
      mRentTypeY = CONST_RENT_TYPE_CODE_A
   Else
      mRentTypeY = ""
   End If
   chkRentTypeA.value = OnChkAll
   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRentTypeY_Click")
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
      cmdToFile.Enabled = True
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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
         If obj.Name = mskOrg(0).Name Then
            obj.Text = gConstOrgFormat
         ElseIf obj.Name = mskOrg(1).Name Then
            obj.Text = gConstOrgFormat
         ElseIf obj.Name = mskDohNo.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
               obj.Text = gConstMachineFormat9
            Else
               obj.Text = gConstMachineFormat8
            End If
         Else
            obj.Text = gConstMskDate
         End If
      End If
   Next
   
   cboRateDoh.listindex = 0
   mRateDoh = ""
   
   chkRentTypeA.value = Unchecked
   chkRentTypeY.value = Unchecked
   chkRentTypeM.value = Unchecked
   chkRentTypeW.value = Unchecked
   chkRentTypeD.value = Unchecked
   chkRentTypeH.value = Unchecked
   
   mRentTypeA = CONST_RENT_TYPE_CODE_A
   mRentTypeY = ""
   mRentTypeM = ""
   mRentTypeW = ""
   mRentTypeD = ""
   mRentTypeH = ""
   
   mCArray.Clear
   mCGridEX.Rebind
'   mDOH_ID = ""
'   mORG_ID = ""
   mDohNo = ""
   cmdExportFile.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
   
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
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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

 
   Dim frm As frmEMSS128
   Set frm = New frmEMSS128
   frm.show vbModal
   Unload frm
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEng_id_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Screen.MousePointer = vbDefault
   frm.show vbModal
   Unload frm
      
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdGroup_rent_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Dim frm As frmEMSS228
   Set frm = New frmEMSS228
   frm.show vbModal

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGroup_Rent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdExportFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value Then
   
      Dim filename As String
      filename = Trim$(txtToFile.Text)
   
      If ExportFile.ExportFile(filename, ColumnName, mCArray) Then GoTo BEFORE_EXIT
      Call MsgBox(GetMsg(Export_Complete), vbInformation)
      
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExportFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMake_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS130
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS130
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      txtMake_id.Text = frm.gBrandId
      txtMake_name.Text = frm.gBrandName
   End If
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_id_Click")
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

   If Not Validate_Data Then mCArray.Clear: mCGridEX.Rebind: GoTo BEFORE_EXIT
   If Not LoadData Then mCArray.Clear: mCGridEX.Rebind: cmdExportFile.Enabled = False: chkToFile.value = False: Frame3.Enabled = False: GoTo BEFORE_EXIT
   cmdExportFile.Enabled = True
   Frame3.Enabled = True
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
   Dim sFormat As String

   Validate_Data = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   'อัตราค่าเช่า ณ วันที่
   If Not Validate_Date(mskDate(0), True, , lblRateRentDate.Caption, , False) Then
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   'ศูนย์เครื่องจักรกล
   If Trim$(mskOrg(1).Text) = gConstOrgFormat Then mskOrg(1).Text = Trim$(mskOrg(0).Text)
   If Trim$(txtToEqTypeCode.Text) = "" Then txtToEqTypeCode.Text = Trim$(txtFromEqTypeCode.Text)
   If Trim$(txtToRentGroupCode.Text) = "" Then txtToRentGroupCode.Text = Trim$(txtFromRentGroupCode.Text)
  
   If Trim$(mskOrg(0).Text) = gConstOrgFormat And Trim$(mskOrg(1).Text) <> gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFrRentOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrg(0).Enabled Then mskOrg(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(mskOrg(0).Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFrRentOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrg(0).Enabled Then mskOrg(0).SetFocus
      GoTo BEFORE_EXIT
   Else
       If Not GetOrg_ID(mskOrg(0), lblFrRentOrg.Caption, txtOrg(0)) Then GoTo BEFORE_EXIT
       If Not GetOrg_ID(mskOrg(1), lblToRentOrg.Caption, txtOrg(1)) Then GoTo BEFORE_EXIT
   End If
   
   If Not CheckOrgFromTo(mskOrg(0).Text, mskOrg(1).Text, "ศูนย์เครื่องจักรกลจาก", "ศูนย์เครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If mskOrg(0).Enabled Then mskOrg(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   'กลุ่มเครื่องจักรกล
   If Not CheckPartTypeFromTo(txtFromRentGroupCode.Text, txtToRentGroupCode.Text, "กลุ่มเครื่องจักรกลจาก", "กลุ่มเครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtFromRentGroupName.Text = "" And txtFromRentGroupCode.Text <> "" Then
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then
         mLock.UnlockUI
         If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtToRentGroupName.Text = "" And txtToRentGroupCode.Text <> "" Then
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_2) Then
         mLock.UnlockUI
         If txtToRentGroupName.Enabled Then txtToRentGroupName.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   'รหัสเครื่องจักรกล
   If Not CheckPartTypeFromTo(txtFromEqTypeCode.Text, txtToEqTypeCode.Text, "รหัสเครื่องจักรกลจาก", "รหัสเครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtToEqTypeCode.Text) <> "" Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      
      If Trim$(txtToEqTypeCode.Text) = Trim$(txtFromEqTypeCode.Text) Then
         Call validateTextBoxRenderGroup(False)
      
         If Trim$(txtFromRentGroupCode.Text) <> "" And Trim$(txtToRentGroupCode.Text) <> "" Then
            If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then GoTo BEFORE_EXIT
            If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_3) Then GoTo BEFORE_EXIT
         End If
      Else
         Call validateTextBoxRenderGroup(True)
      End If
   End If
   
   'ประเภทค่าเช่า
   If chkRentTypeA.value = Unchecked And chkRentTypeM.value = Unchecked And _
      chkRentTypeW.value = Unchecked And chkRentTypeD.value = Unchecked And _
      chkRentTypeH.value = Unchecked And chkRentTypeY.value = Unchecked Then
      Call GetResMsg(0, GetMsg(Require_Check_InGrid, lblRentType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If chkRentTypeA.Enabled Then chkRentTypeA.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   'ยี่ห้อเครื่องจักรกล
   If Trim$(txtMake_id.Text) <> "" Then
      If Not ValidateMake_id Then GoTo BEFORE_EXIT
   End If
      
   'ปี ค.ศ. ที่ผลิต
   If Trim$(txtEqYear.Text) <> "" Then 'ปี
      If Not IsNumeric(txtEqYear.Text) Or Len(txtEqYear.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEqYear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEqYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData() As String, pDataReturn() As String
   Dim i As Long, j As Long, lngRowCount As Long, lngRowCount2 As Long, lngColCount As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   
   Dim pOwnerOrgCode As String: Dim pOwnerOrgName As String
   Dim pDohID As String: Dim pDohNo As String
   Dim pEqTypeCode As String: Dim pRentGroupCode As String
   Dim pRentGroupName As String: Dim pEqMakeCode As String
   Dim pEqMakeName As String: Dim pEqModelCode As String
   Dim pEqModelName As String: Dim pMfgYear As String
   Dim pRateDohFlag As String: Dim pRentTypeName As String
   Dim pRateTypeName As String:
   Dim pRate01Amt As String
   Dim pRateDocNO As String
   Dim pStepNO As String
   Dim bHaveData As Boolean
   
   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT
   
   ' *** Call Service ***
   If Not CallService(gSASc, "E2_SrhCurRentRate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSASc, rcode, , "อัตราค่าเช่าปัจจุบัน") Then GoTo BEFORE_EXIT

   'Output Data
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   
   lngRowCount = Val(sData)
   
   If lngRowCount = 0 Then
      Call MsgBox(GetMsg(No_Data_Found, "อัตราค่าเช่าปัจจุบัน"), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
  
   ReDim pDataReturn(CONST_COL_COUNT - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, RowPipe, lngRowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   

   
   For i = 0 To lngRowCount - 1
      
      Call cls.SetValue(i, "RECORD")
      
      pOwnerOrgCode = cls.GetValue(i)
      pOwnerOrgName = cls.GetValue(i)
      pDohID = cls.GetValue(i)
      pDohNo = cls.GetValue(i)
      pEqTypeCode = cls.GetValue(i)
      pRentGroupCode = cls.GetValue(i)
      pRentGroupName = cls.GetValue(i)
      pEqMakeCode = cls.GetValue(i)
      pEqMakeName = cls.GetValue(i)
      pEqModelCode = cls.GetValue(i)
      pEqModelName = cls.GetValue(i)
      pMfgYear = cls.GetValue(i)

      pData(CONST_ORG_CODE) = pOwnerOrgCode
      pData(CONST_ORG_NAME) = pOwnerOrgName
      pData(CONST_RENT_GROUP_CODE) = pEqTypeCode & "-" & pRentGroupCode
      pData(CONST_RENT_GROUP_NAME) = pRentGroupName
      pData(CONST_DOH_NO) = Format_Machine(pDohNo)
      pData(CONST_EQ_MAKE) = pEqMakeName
      pData(CONST_EQ_MODEL) = pEqModelName
      pData(CONST_MFG_YEAR) = pMfgYear

      
      
      lngRowCount2 = Val(gSASc.SASDGetValue(rcode, "RATE_COUNT[" & i & "]"))
      
      Set cls2 = New clsPipeData
      Call cls2.init(gSASc, RowPipe, lngRowCount2, CONST_COL_COUNT, rcode)
      
      If lngRowCount2 = 0 Then
'         pData(CONST_RENT_TYPE) = "-"
'         pData(CONST_RATE_TYPE) = "-"
'         pData(CONST_RATE_DOC_NO) = "-"
'         pData(CONST_STEP_NO) = "-"
'         pData(CONST_RATE_AMT) = "-"
'         mCArray.Add pData
      End If
      
      For j = 0 To lngRowCount2 - 1
         bHaveData = True
         'If j <> 0 Then ReDim pData(CONST_COL_COUNT - 1) As String
         Call cls2.SetValue(j, "RATE_ROW[" & i & "]")
         
       'O|รายเดือน|กลุ่มเครื่องจักรกล|240/บช/03/54/00001|1|88888.00
       
         pRateDohFlag = cls2.GetValue(j)
         pRentTypeName = cls2.GetValue(j)
         pRateTypeName = cls2.GetValue(j)
         pRateDocNO = cls2.GetValue(j)
         pStepNO = cls2.GetValue(j)
         pRate01Amt = cls2.GetValue(j)
         
   
         Select Case pRateDohFlag
            Case "I"
               pData(CONST_RATE_DOH_IN) = "ในกรม"
               pData(CONST_RATE_DOH_OUT) = ""
            Case "O"
               pData(CONST_RATE_DOH_OUT) = "นอกกรม"
               pData(CONST_RATE_DOH_IN) = ""
         End Select
            
'         pData(CONST_RATE_DOH) = IIf(pRateDohFlag = "I", "ในกรม", "นอกกรม")
         pData(CONST_RENT_TYPE) = pRentTypeName
         pData(CONST_RATE_TYPE) = pRateTypeName
         pData(CONST_RATE_DOC_NO) = pRateDocNO
         pData(CONST_STEP_NO) = pStepNO
         pData(CONST_RATE_AMT) = Format_Number(pRate01Amt, 2)
         mCArray.Add pData
         ReDim pData(CONST_COL_COUNT - 1) As String
      Next j
      

   Next i
   If Not bHaveData Then
      Call MsgBox(GetMsg(No_Data_Found, "อัตราค่าเช่าปัจจุบัน"), vbExclamation, MSG_TITLE_EXCLAMATION)
   End If
   mCGridEX.Rebind

   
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

   Dim pBudgetEquipType As String: Dim pRateRentDate As String
   Dim pOrgCodeFrom As String: Dim pOrgCodeTo As String
   Dim pEqTypeCodeFrom As String: Dim pEqTypeCodeTo As String
   Dim pRentGroupCodeFrom As String: Dim pRentGroupCodeTo As String
   Dim pEqMakeCode As String: Dim pEqModel As String: Dim pEqModelLike As String:
   Dim pDohNo As String: Dim pEqYY As String: Dim pRateDoh As String
   Dim pRentTypeA As String: Dim pRentTypeM As String: Dim pRentTypeY As String
   Dim pRentTypeW As String: Dim pRentTypeD As String
   Dim pRentTypeH As String: Dim pformat As String
     
   AddVarData = False

   pBudgetEquipType = ""
   pRateRentDate = ""
   pOrgCodeFrom = ""
   pOrgCodeTo = ""
   pEqTypeCodeFrom = ""
   pEqTypeCodeTo = ""
   pRentGroupCodeFrom = ""
   pRentGroupCodeTo = ""
   pEqMakeCode = ""
   pEqModel = ""
   pEqModelLike = "Y"
   pDohNo = ""
   pEqYY = ""
   pRateDoh = ""
   pRentTypeA = ""
   pRentTypeM = ""
   pRentTypeW = ""
   pRentTypeD = ""
   pRentTypeH = ""
   pformat = ""
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      pformat = gConstMachineFormat9
   Else 'นอกเงินทุน
      pformat = gConstMachineFormat8
   End If

   pBudgetEquipType = gCurrBudgetEquipType
   pRateRentDate = DateDMY2YMD(Trim$(mskDate(0).Text))
   pOrgCodeFrom = Format_Org(Trim$(mskOrg(0).Text), False)
   If Trim$(mskOrg(1).Text) <> gConstOrgFormat Then pOrgCodeTo = Format_Org(Trim$(mskOrg(1).Text), False)
   If Trim$(txtFromEqTypeCode.Text) <> "" Then pEqTypeCodeFrom = Trim$(txtFromEqTypeCode.Text)
   If Trim$(txtToEqTypeCode.Text) <> "" Then pEqTypeCodeTo = Trim$(txtToEqTypeCode.Text)
   If Trim$(txtFromRentGroupCode.Text) <> "" Then pRentGroupCodeFrom = Trim$(txtFromRentGroupCode.Text)
   If Trim$(txtToRentGroupCode.Text) <> "" Then pRentGroupCodeTo = Trim$(txtToRentGroupCode.Text)
   If Trim$(txtMake_id.Text) <> "" Then pEqMakeCode = Trim$(txtMake_id.Text)
   If Trim$(txtModel.Text) <> "" Then pEqModel = ReplaceStarWithPercent(Trim$(txtModel.Text), pEqModelLike)
   If Trim$(txtEqYear.Text) <> "" Then pEqYY = Trim$(txtEqYear.Text)
   If Trim$(mskDohNo.Text) <> pformat Then pDohNo = Format_Machine(Trim$(mskDohNo.Text), False)
   
   mRentTypeA = IIf(Val(chkRentTypeA.value) <> 0, CONST_RENT_TYPE_CODE_A, "")
   mRentTypeY = IIf(Val(chkRentTypeY.value) <> 0, CONST_RENT_TYPE_CODE_Y, "")
   mRentTypeM = IIf(Val(chkRentTypeM.value) <> 0, CONST_RENT_TYPE_CODE_M, "")
   mRentTypeW = IIf(Val(chkRentTypeW.value) <> 0, CONST_RENT_TYPE_CODE_W, "")
   mRentTypeD = IIf(Val(chkRentTypeD.value) <> 0, CONST_RENT_TYPE_CODE_D, "")
   mRentTypeH = IIf(Val(chkRentTypeH.value) <> 0, CONST_RENT_TYPE_CODE_H, "")

   If mRateDoh <> "" Then pRateDoh = mRateDoh
   If mRentTypeA <> "" Then pRentTypeA = mRentTypeA
   If mRentTypeY <> "" Then pRentTypeY = mRentTypeY
   If mRentTypeM <> "" Then pRentTypeM = mRentTypeM
   If mRentTypeW <> "" Then pRentTypeW = mRentTypeW
   If mRentTypeD <> "" Then pRentTypeD = mRentTypeD
   If mRentTypeH <> "" Then pRentTypeH = mRentTypeH
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", pBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RATE_RENT_DATE", pRateRentDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_FROM", pOrgCodeFrom) Then GoTo BEFORE_EXIT
   
   If Trim$(pOrgCodeFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_TO", pOrgCodeTo) Then GoTo BEFORE_EXIT
   End If

   If Trim$(pEqTypeCodeFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FR", pEqTypeCodeFrom) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pEqTypeCodeTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", pEqTypeCodeTo) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(pRentGroupCodeFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE_FR", pRentGroupCodeFrom) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pRentGroupCodeTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE_TO", pRentGroupCodeTo) Then GoTo BEFORE_EXIT
   End If
   
   '=============
   If Trim$(pEqMakeCode) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", pEqMakeCode) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pEqModel) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_NAME", pEqModel) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_NAME_LIKE", pEqModelLike) Then GoTo BEFORE_EXIT
   
   If Trim$(pDohNo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", pDohNo) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(pEqYY) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_YY", pEqYY) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(pRateDoh) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RATE_DOH_FLAG", pRateDoh) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE_ALL", pRentTypeA) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE_M", pRentTypeM) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE_W", pRentTypeW) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE_D", pRentTypeD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE_H", pRentTypeH) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE_A", pRentTypeY) Then GoTo BEFORE_EXIT

   
   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function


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
   mLock.UnlockUI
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
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename

   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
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
'On Error GoTo ErrHandle
'Dim PathName As String
'
'   cmdDialog.FileName = ""
'   cmdDialog.DialogTitle = "ระบุชื่อ File"
'   cmdDialog.InitDir = gAppPathReport
'   cmdDialog.DefaultExt = "txt"
'   cmdDialog.Flags = cdlOFNOverwritePrompt
'   cmdDialog.Filter = FilterPic
'   cmdDialog.FilterIndex = 1
'   cmdDialog.ShowSave
'   PathName = cmdDialog.FileName
'
'   If PathName = "" Then
'      txtToFile.Text = ""
'      chkToFile.value = Unchecked
'      txtToFile.Locked = True
'      cmdToFile.enabled = True
'      GoTo BEFORE_EXIT
'   Else
'      txtToFile.Text = PathName
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
'   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub
Private Sub Command1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Dim frm As frmEMSS229
   Set frm = New frmEMSS229
   frm.show vbModal
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS229
   Set frm = New frmEMSS229
   frm.show vbModal
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Dim frm As frmEMSS228
   Set frm = New frmEMSS228
   frm.show vbModal

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'===================================== Event =====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call initCombo
   
   mskDohNo.Mask = GetDohMask
   
   cboRateDoh.listindex = 0
   mRateDoh = ""
   
   
   mRentTypeA = CONST_RENT_TYPE_CODE_A
   mRentTypeM = CONST_RENT_TYPE_CODE_M
   mRentTypeW = CONST_RENT_TYPE_CODE_W
   mRentTypeD = CONST_RENT_TYPE_CODE_D
   mRentTypeH = CONST_RENT_TYPE_CODE_H
   
   cmdExportFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrg(0).Text = gUser.ORG_NAME
   
   bFromLoad = True
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   
'################# DISABLE RENT GROUP #############
   txtFromRentGroupCode.Text = ""
   txtFromRentGroupName.Text = ""
   txtToRentGroupCode.Text = ""
   txtToRentGroupName.Text = ""
   
   txtFromRentGroupCode.Enabled = False
   cmdFromRentGroupCode.Enabled = False
   txtToRentGroupCode.Enabled = False
   cmdToRentGroupCode.Enabled = False
'##################################################
   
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

Private Sub initCombo()
On Error GoTo ErrHandle

   'If Not LoadDataCbo_RentType(cboRentType, mRentType(), True, True) Then GoTo BEFORE_EXIT
   Call LoadRateDoh
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub

Private Sub LoadRateDoh()
Dim i As Integer
On Error Resume Next

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With cboRateDoh
      .Clear
      .AddItem "ทั้งหมด"
      .AddItem "ในกรม"
      .AddItem "นอกกรม"
   End With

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

'===================================== Button ====================================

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

Private Sub cboRateDoh_LostFocus()
On Error GoTo ErrHandle
   Dim pRateDoh As String
   
   pRateDoh = ""
   pRateDoh = cboRateDoh.listindex
   
   If pRateDoh = "0" Then
      mRateDoh = ""
   ElseIf pRateDoh = "1" Then
      mRateDoh = CONST_RATE_DOH_I
   Else
      mRateDoh = CONST_RATE_DOH_O
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRateDoh_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   Err.Raise gErrhandler.LastErrNo, "mskDate_Change", gErrhandler.LastErrMsg
End Sub

' ********************************* RENT_ORG *****************************
Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg(Index).Text = ""

   Call ClearGrid
   
   txtToFile.Text = ""
   cmdExportFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False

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
      
      If Not modLookup.GetOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskOrg(Index)) Then GoTo BEFORE_EXIT
    
      mskOrg(Index).Text = pOrgCode & "-" & pOrgSubCode
      txtOrg(Index).Text = pOrgName
      mOrgId(Index) = pOrgID
      
      'If Not LoadDataOrg(mskOrg(Index), "หน่วยงานต้นสังกัด", sOrg_name, sORG_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrg(Index).Enabled Then mskOrg(Index).SetFocus: GoTo BEFORE_EXIT
      'txtOrg(Index).Text = sOrg_name
     ' mORG_ID = sOrg_ID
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
   frm.show vbModal
   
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
   
   If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(False) 'ENABLE
   ElseIf Trim$(txtFromEqTypeCode.Text) <> Trim$(txtToEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(True) 'DISABLE
   ElseIf Trim$(txtFromEqTypeCode.Text) <> "" Then
      Call validateTextBoxRenderGroup(False) 'ENABLE
   Else
      Call validateTextBoxRenderGroup(True) 'DISABLE
   End If

   Call ClearGrid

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
      
'      Call validateTextBoxRenderGroup(True)
      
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


Private Sub txtMake_id_Change()
On Error GoTo ErrHandle

   txtMake_name.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_id_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMake_id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtMake_id.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateMake_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateMake_id() As Boolean
On Error GoTo ErrHandle
ValidateMake_id = False

   If txtMake_id.Locked = True Then ValidateMake_id = True: GoTo BEFORE_EXIT

   If Trim$(txtMake_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMake.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtMake_id.Text) Or Len(Trim$(txtMake_id.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblMake.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataMake_id Then
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
ValidateMake_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMake_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMake_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataMake_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sBrandId As String

   LoadDataMake_id = False
   
   sBrandId = Trim$(txtMake_id.Text)

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipMake", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipMake" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblMake.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   txtMake_name.Text = gSASc.SASDGetValue(rcode, "EQ_MAKE_NAME")


   LoadDataMake_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMake_id", gErrhandler.LastErrMsg
End Function

Private Sub txtToEqTypeCode_Change()
On Error GoTo ErrHandle
   
   txtToEqTypeName.Text = ""
   
   If Trim$(txtFromEqTypeCode.Text) <> Trim$(txtToEqTypeCode.Text) Then
      txtToRentGroupCode.Text = ""
      txtToRentGroupName.Text = ""
   End If
   
   If Trim$(txtToEqTypeCode.Text) = Trim$(txtFromEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(False)
      GoTo BEFORE_EXIT
   End If
             
   Call validateTextBoxRenderGroup(True)
   
   Call ClearGrid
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
      Call validateTextBoxRenderGroup(True)
   End If
   
   If Trim$(txtToEqTypeCode.Text) = Trim$(txtFromEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(False) 'ENABLE
      GoTo BEFORE_EXIT
   End If
             
'Call validateTextBoxRenderGroup(True)
   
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
      frm.show vbModal
      If Not frm.SelectCancel Then
         txtFromEqTypeCode.Text = frm.gId
         txtFromEqTypeName.Text = frm.gDesc
         txtFromRentGroupCode.Text = ""
         txtFromRentGroupName.Text = ""
         
         If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
            Call validateTextBoxRenderGroup(False) 'ENABLE
         ElseIf Trim$(txtFromEqTypeCode.Text) <> Trim$(txtToEqTypeCode.Text) Then
            Call validateTextBoxRenderGroup(True) 'DISABLE
         ElseIf Trim$(txtFromEqTypeCode.Text) <> "" Then
            Call validateTextBoxRenderGroup(False) 'ENABLE
         Else
            Call validateTextBoxRenderGroup(True) 'DISABLE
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
      frm.show vbModal
      If Not frm.SelectCancel Then
         txtToEqTypeCode.Text = frm.gId
         txtToEqTypeName.Text = frm.gDesc
         txtToRentGroupCode.Text = ""
         txtToRentGroupName.Text = ""
         
         If Trim$(txtToEqTypeCode.Text) = Trim$(txtFromEqTypeCode.Text) Then
            Call validateTextBoxRenderGroup(False)
            GoTo BEFORE_EXIT
         End If
                   
         Call validateTextBoxRenderGroup(True)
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
         frm.show vbModal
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
         frm.show vbModal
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





' ************************************ RENT_GROUP *********************************
Private Sub txtFromRentGroupCode_Change()
On Error GoTo ErrHandle

   txtFromRentGroupName.Text = ""
   
   Call ClearGrid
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

   If KeyCode = 13 Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then Call ClearField_NonClear_EqTypeCode(CONST_MODE_EQ_TYPE_CODE_1):   GoTo BEFORE_EXIT
      If Not CheckKeyDown_Permission(cmdFromRentGroupCode.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then Call ClearField_NonClear_Rentgroup(CONST_MODE_RENT_GROUP_CODE_1):    GoTo BEFORE_EXIT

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
      txtFromRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Or pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
      txtToRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   End If
   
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
   
   Call ClearGrid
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
   If KeyCode = 13 Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_3) Then GoTo BEFORE_EXIT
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



Private Sub ClearField_NonClear_EqTypeCode(ByVal pMode As String)
On Error GoTo ErrHandle
Dim obj As control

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
      'If Not mFromLoad Then mLock.UnlockUI: If txtFromRentGroupCode.enabled Then txtFromRentGroupCode(0).SetFocus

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
     'If Not mFromLoad Then mLock.UnlockUI: If txtToRentGroupCode.enabled Then txtToRentGroupCode(1).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_Rentgroup")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_Rentgroup", gErrhandler.LastErrMsg
End Sub




' ***************************** DOH_NO ****************************
Private Sub mskDohNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   cmdExportFile.Enabled = False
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
Dim sORG_ID As String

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
   'mDOH_ID = Trim$(sDOH_ID)

   GetDataintomskDohNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataintomskDohNo")
   Err.Raise gErrhandler.LastErrNo, "GetDataintomskDohNo", gErrhandler.LastErrMsg
End Function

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

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.show vbModal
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

