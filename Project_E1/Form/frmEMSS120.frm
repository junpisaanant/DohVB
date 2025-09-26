VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS120 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7380
   ClientLeft      =   570
   ClientTop       =   3045
   ClientWidth     =   11970
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7380
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7500
      Top             =   6660
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2130
      Left            =   0
      TabIndex        =   25
      Top             =   0
      Width           =   11715
      Begin EMS.SmartTextBox txtOrgid_from 
         Height          =   315
         Left            =   1965
         TabIndex        =   47
         Top             =   660
         Visible         =   0   'False
         Width           =   855
         _ExtentX        =   1508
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
      Begin VB.ComboBox cboEQ_Status 
         Height          =   315
         Left            =   4350
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   1740
         Width           =   3105
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   9165
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   1740
         Width           =   1230
      End
      Begin VB.CommandButton cmdOrgId_To 
         Caption         =   "..."
         Height          =   300
         Left            =   7050
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin VB.CommandButton cmdIn_id_to 
         Caption         =   "..."
         Height          =   300
         Left            =   7050
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdIn_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2865
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdDohNo 
         Caption         =   "..."
         Height          =   300
         Left            =   2895
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1020
         Width           =   315
      End
      Begin VB.CommandButton cmdOrgId_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2865
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10275
         TabIndex        =   24
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10275
         TabIndex        =   23
         Top             =   300
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtEngId_From 
         Height          =   315
         Left            =   1965
         TabIndex        =   0
         Top             =   300
         Width           =   855
         _ExtentX        =   1508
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtEngName_from 
         Height          =   315
         Left            =   3225
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   300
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
      Begin EMS.SmartTextBox txtRunning_Num 
         Height          =   315
         Left            =   1635
         TabIndex        =   16
         Top             =   1380
         Width           =   1200
         _ExtentX        =   2117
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
      Begin EMS.SmartTextBox txtOrgName_From 
         Height          =   315
         Left            =   3225
         TabIndex        =   8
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
      Begin EMS.SmartTextBox txtEng_name_eng 
         Height          =   315
         Left            =   4350
         TabIndex        =   17
         Top             =   1380
         Width           =   1605
         _ExtentX        =   2831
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
      Begin EMS.SmartTextBox txtCom 
         Height          =   315
         Left            =   4350
         TabIndex        =   14
         Top             =   1020
         Width           =   2430
         _ExtentX        =   4286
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
      Begin EMS.SmartTextBox txtEngine_num 
         Height          =   315
         Left            =   9165
         TabIndex        =   15
         Top             =   1020
         Width           =   2475
         _ExtentX        =   4366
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
      Begin EMS.SmartTextBox txtEngine_cur_num 
         Height          =   315
         Left            =   9165
         TabIndex        =   18
         Top             =   1380
         Width           =   2475
         _ExtentX        =   4366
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
      Begin MSMask.MaskEdBox mskNum_id 
         Height          =   300
         Left            =   1635
         TabIndex        =   12
         Top             =   1020
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName_To 
         Height          =   315
         Left            =   7410
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   660
         Width           =   2775
         _ExtentX        =   4895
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
      Begin EMS.SmartTextBox txtEngId_To 
         Height          =   315
         Left            =   6150
         TabIndex        =   3
         Top             =   300
         Width           =   855
         _ExtentX        =   1508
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtEngName_to 
         Height          =   315
         Left            =   7410
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   300
         Width           =   2775
         _ExtentX        =   4895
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
      Begin MSMask.MaskEdBox mskOrgid_from 
         Height          =   315
         Left            =   1965
         TabIndex        =   6
         Top             =   660
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid_To 
         Height          =   300
         Left            =   6150
         TabIndex        =   9
         Top             =   660
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtModel 
         Height          =   315
         Left            =   1635
         TabIndex        =   19
         Top             =   1740
         Width           =   1200
         _ExtentX        =   2117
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
      Begin EMS.SmartTextBox txtYearUse 
         Height          =   315
         Left            =   10995
         TabIndex        =   22
         Top             =   1740
         Width           =   645
         _ExtentX        =   1138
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
      Begin VB.Label lblYearUse 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี ค.ศ."
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   10395
         TabIndex        =   46
         Top             =   1800
         Width           =   555
      End
      Begin VB.Label lblEQ_Status 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   2760
         TabIndex        =   45
         Top             =   1800
         Width           =   1545
      End
      Begin VB.Label lblModel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รุ่นเครื่องยนต์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   44
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   8550
         TabIndex        =   43
         Top             =   1800
         Width           =   555
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5790
         TabIndex        =   42
         Top             =   660
         Width           =   315
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5790
         TabIndex        =   41
         Top             =   300
         Width           =   315
      End
      Begin VB.Label lblCom 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขตัวรถ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3180
         TabIndex        =   40
         Top             =   1065
         Width           =   1125
      End
      Begin VB.Label lblEng_name_eng 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขทะเบียน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3030
         TabIndex        =   39
         Top             =   1380
         Width           =   1275
      End
      Begin VB.Label lblEngine_Num 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องยนต์ที่จดทะเบียน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6750
         TabIndex        =   38
         Top             =   1065
         Width           =   2355
      End
      Begin VB.Label lblEngine_Cur_Num 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องยนต์ที่อยู่ปัจจุบัน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6810
         TabIndex        =   37
         Top             =   1395
         Width           =   2295
      End
      Begin VB.Label lblRunning 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Running Number"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   300
         TabIndex        =   36
         Top             =   1380
         Width           =   1275
      End
      Begin VB.Label lblEngId 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   705
         TabIndex        =   35
         Top             =   300
         Width           =   1200
      End
      Begin VB.Label lblEquipNum 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   15
         TabIndex        =   34
         Top             =   1020
         Width           =   1560
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   45
         TabIndex        =   33
         Top             =   660
         Width           =   1860
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   27
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "กลับ"
      Height          =   375
      Left            =   10335
      TabIndex        =   32
      Top             =   6600
      Width           =   1335
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   4260
      Left            =   0
      TabIndex        =   26
      Top             =   2175
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   7514
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      UseEvenOddColor =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   11
      Column(1)       =   "frmEMSS120.frx":0000
      Column(2)       =   "frmEMSS120.frx":017C
      Column(3)       =   "frmEMSS120.frx":02AC
      Column(4)       =   "frmEMSS120.frx":03D8
      Column(5)       =   "frmEMSS120.frx":0534
      Column(6)       =   "frmEMSS120.frx":067C
      Column(7)       =   "frmEMSS120.frx":07AC
      Column(8)       =   "frmEMSS120.frx":08D8
      Column(9)       =   "frmEMSS120.frx":0A18
      Column(10)      =   "frmEMSS120.frx":0B54
      Column(11)      =   "frmEMSS120.frx":0C94
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS120.frx":0DA0
      FormatStyle(2)  =   "frmEMSS120.frx":0E80
      FormatStyle(3)  =   "frmEMSS120.frx":0FDC
      FormatStyle(4)  =   "frmEMSS120.frx":108C
      FormatStyle(5)  =   "frmEMSS120.frx":1140
      FormatStyle(6)  =   "frmEMSS120.frx":1218
      FormatStyle(7)  =   "frmEMSS120.frx":12D0
      ImageCount      =   0
      PrinterProperties=   "frmEMSS120.frx":12F0
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1410
      TabIndex        =   28
      Top             =   6510
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   31
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   30
         Top             =   180
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   29
         Top             =   210
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmEMSS120"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS120"
Private Const SCREEN_ID = "EMSS120"
Private Const TITLE_NAME = "สืบค้นข้อมูลเครื่องจักรกล"
Private Const RENDER_OPT_ENG = 0
Private Const RENDER_OPT_ORG = 1

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private mEngIDFrom As Dictionary
Private mOrgCodeFrom As Dictionary
Private mEngIDFromArray() As String
Private mOrgCodeFromArray() As String
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mConstMachineFormat As String

Private BUDGET_EQUIP_TYPE As String
Private ENG_ID_FROM As String
Private ENG_ID_TO As String
Private ORG_ID_FROM As String
Private ORG_ID_TO As String

Private Const CONST_COL_COUNT_EQUIP_STATUS = 2

Private Enum CCOL
    C_ORDER_NO = 0
    C_DOH_NO
    C_LICENSE_NUM
    C_CHASSIS_NUM
    C_ENGINE_CUR_NUM
    C_ENGINE_NUM
    C_EQ_MAKE_NAME
    C_EQ_MODEL_NAME
    C_ORG_CODE
    C_ORG_NAME
    C_RENT_ORG_CODE
    C_RENT_ORG_NAME
    C_DISPASAL_DATE
    C_EQ_SET_TYPE_NAME
    C_REPL_DOH_NO
    C_REPL_DOH_YEAR
    C_EQ_STATUS_NAME
    C_EQ_TYPE_CODE
    C_RENTER_CODE
    C_RENTER_NAME
    C_METER
    C_COUNT
End Enum


Private mCArray_EquipStatus As CgrdArray
Private Enum COL
   EQUIP_STATUS = 0
   EQUIP_STATUS_NAME
End Enum

Private Sub cboEQ_Status_Click()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEQ_Status_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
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

   If chkToFile.value = checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.enabled = False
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

Private Sub cmdIn_id_Click()
On Error GoTo ErrHandle
'Dim frm As frmEMSS129
Dim frm As frmEMSS120_1
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   'Set frm = New frmEMSS129
   Set frm = New frmEMSS120_1
   
   frm.selectedTypeCode = mEngIDFrom
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
     Set mEngIDFrom = frm.selectedTypeCode
     mEngIDFromArray = frm.selectedTypeCodeArray
     Call renderTxtId(mEngIDFrom, RENDER_OPT_ENG)
'     txtEngId_From.Text = frm.gId
     txtEngName_from.Text = frm.gDesc
   End If
   Unload frm
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_to_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngId_To.Text = frm.gId
         txtEngName_to.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_to_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_From_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
    
    'Dim frm As frmEMSS138
    Dim frm As frmEMSS120_2
    Dim sData As String
    
    'Set frm = New frmEMSS138
    Set frm = New frmEMSS120_2
    frm.gService_Type = gOrgLevel.Department
    frm.gAmphur_Level = "Y"
    frm.selectedOrgCode = mOrgCodeFrom
    Load frm
    frm.Show vbModal
    
    If Not frm.SelectCancel Then
        Set mOrgCodeFrom = frm.selectedOrgCode
        mOrgCodeFromArray = frm.selectedOrgCodeArray
        Call renderTxtId(mOrgCodeFrom, RENDER_OPT_ORG)
        If frm.gORG_NAME <> "" Then txtOrgName_From.Text = frm.gORG_NAME
    End If
    mLock.UnlockUI
    If mskOrgid_from.Visible = True Then
        mskOrgid_from.SetFocus
    End If
    Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_To, txtOrgName_To)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_To_Click")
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
Dim ErrCode As Long
Dim tmpArray As CgrdArray
'#############  Load Form Preview ################
   Load frmPreview
      
   Set mClsReport = New clsRptEMSS120

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set tmpArray = New CgrdArray
   Call CloneCGridArray(mArray, tmpArray)
   Set mClsReport.CGridArray = tmpArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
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

   Screen.MousePointer = vbHourglass
   
   
   If Not ValidateData Then
      mArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT:
   End If
   
'   Call CheckFromTo
      
   If Not LoadData Then
      mArray.Clear
      mGridEX.Rebind
      cmdPrint.enabled = True
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = False
   Else
      cmdPrint.enabled = True
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = True
      mLock.UnlockUI
      GridDetail.SetFocus
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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
      mskNum_id.Text = frm.DOH_NO
   End If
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

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      'cmdToFile.Enabled = False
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

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Set mCArray_EquipStatus = New CgrdArray
   mEngIDFromArray = Split("")
   mOrgCodeFromArray = Split("")
   
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType 'gSelectBudget
   
   Call initGrid
   Call LoadDataEquipStatus
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskNum_id.Mask = gConstMachineMask9
      mConstMachineFormat = gConstMachineFormat9
   Else ' นอกเงินทุน
      mskNum_id.Mask = gConstMachineMask8
      mConstMachineFormat = gConstMachineFormat8
   End If
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

   cboStatus.AddItem ""
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ที่มีอยู่"
   cboStatus.AddItem "จำหน่ายแล้ว"
   cboStatus.listindex = -1
   
   mskOrgid_from.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   If mOrgCodeFrom Is Nothing Then Set mOrgCodeFrom = New Dictionary
   mOrgCodeFrom.Add mskOrgid_from.Text, mskOrgid_from.Text
   txtOrgName_From.Text = gUser.org_name
'   txtYear.Text = gUser.Default_Budget_Year
   ReDim mOrgCodeFromArray(0) As String
   mOrgCodeFromArray(0) = mskOrgid_from.Text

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set mCArray_EquipStatus = Nothing
   'Set frmEMSS120 = Nothing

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
   Set mLock = Nothing
   Set frmEMSS120 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskNum_id_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskNum_id_GotFocus()
On Error GoTo ErrHandle

   If mskNum_id.Text <> mConstMachineFormat Then Call SetHighLightMaskEdBox(mskNum_id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_Id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_Change()
On Error GoTo ErrHandle

   txtOrgName_From.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_from_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_from)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    If KeyCode = 13 Then
        If mskOrgid_from = gConstOrgFormat Then
            GoTo BEFORE_EXIT
        End If
        If Not Validate_Org(mskOrgid_from, , "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then
            mLock.UnlockUI
            mskOrgid_from.SetFocus
            GoTo BEFORE_EXIT
        End If
        If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then
            mLock.UnlockUI
            mskOrgid_from.SetFocus
            GoTo BEFORE_EXIT
        End If
    End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_Change()
On Error GoTo ErrHandle

   txtOrgName_To.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_To = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_To, , "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCom_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEng_name_eng_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_name_eng_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEngid_From_Change()
On Error GoTo ErrHandle

   txtEngName_from.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_From)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_From.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_KeyDown")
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
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
      
   Next
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If
   
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Locked = True
   Frame3.enabled = False
   mLock.UnlockUI
   txtEngId_From.SetFocus
   Call renderSingleIdTxtEngId_From("")
   Call defaultOrgid_from(True)
   
   Set mEngIDFrom = Nothing
   ReDim mEngIDFromArray(0) As String
   
   Set mOrgCodeFrom = Nothing
   ReDim mOrgCodeFromArray(0) As String
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim obj As control
   Dim isFromSetFocus As Boolean
    Dim invlBreak As Boolean

   ValidateData = False
   invlBreak = False
   
   ENG_ID_FROM = Trim$(txtEngId_From.Text)
   ENG_ID_TO = Trim$(txtEngId_To.Text)
   ORG_ID_FROM = Trim$(mskOrgid_from.Text)
   ORG_ID_TO = Trim$(mskOrgid_To.Text)

   If ENG_ID_FROM = "" And ENG_ID_TO = "" _
      And ORG_ID_FROM = gConstOrgFormat And ORG_ID_TO = gConstOrgFormat _
      And Trim$(txtOrgid_from.Text) = "" _
      And Trim$(mskNum_id.Text) = mConstMachineFormat And Trim$(txtCom.Text) = "" _
      And Trim$(txtEngine_num.Text) = "" And Trim$(txtEngine_cur_num.Text) = "" _
      And Trim$(txtRunning_Num.Text) = "" And Trim$(txtEng_name_eng.Text) = "" _
      And Trim$(txtModel.Text) = "" And cboEQ_Status.listindex <= 0 _
      And (cboStatus.listindex <= 0) _
      And Trim$(txtYearUse.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEngId_From.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '******************ENG_ID***************'
    If UBound(mEngIDFromArray) > 0 Then
        Dim i As Long
        
        For i = LBound(mEngIDFromArray) To UBound(mEngIDFromArray)
'            txtEngId_To.Text = mEngIDFromArray(i)
'            If Not ValidateEng_id(txtEngId_To, txtEngName_from, lblEngId.Caption & "เริ่มต้น") Then
            If Not ValidateEng_ids(mEngIDFromArray(i), lblEngId.Caption & "เริ่มต้น") Then
                invlBreak = True
            End If
        Next
        If invlBreak Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEngId_To.Text = "'"
            txtEngId_From.SetFocus
        End If
    Else
        If ENG_ID_FROM <> "" Then
            If Not ValidateEng_id(txtEngId_From, txtEngName_from, lblEngId.Caption & "เริ่มต้น") Then GoTo BEFORE_EXIT
            If ENG_ID_TO = "" Then
                txtEngId_To.Text = txtEngId_From.Text
                If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
            End If
        End If
        
        If ENG_ID_TO <> "" Then
            If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
            If ENG_ID_FROM = "" Then
                Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                mLock.UnlockUI
                txtEngId_From.SetFocus
                GoTo BEFORE_EXIT
            End If
            If val(ENG_ID_FROM) > val(ENG_ID_TO) Then
                Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                mLock.UnlockUI
                txtEngId_To.SetFocus
                GoTo BEFORE_EXIT
            End If
        End If
    End If
   
   '******************ORG_ID***************'
    If mskOrgid_from.Text = gConstOrgFormat And mskOrgid_To.Text = gConstOrgFormat _
    And txtOrgid_from.Text <> "" Then
        Dim orgCodeCounter As Long
        
        For orgCodeCounter = LBound(mOrgCodeFromArray) To UBound(mOrgCodeFromArray)
            'If Not Global_Validate_OrgCode(mskOrgid_from, txtOrgName_From, "ศูนย์เครื่องจักรกลจาก", True) Then
            If Not Validate_MskOrgAddressS(mOrgCodeFromArray(orgCodeCounter), True, "ศูนย์เครื่องจักรกลจาก") Then
                invlBreak = True
                Exit For
            End If
        Next
        If invlBreak Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblEquipNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtOrgid_from.SetFocus
        End If
    Else
        If Not Global_Validate_OrgCode_FromTo(mskOrgid_from, mskOrgid_To, txtOrgName_From, txtOrgName_To, False, isFromSetFocus) Then
            mLock.UnlockUI
            If isFromSetFocus Then
                If mskOrgid_from.enabled Then mskOrgid_from.SetFocus
            Else
                If mskOrgid_To.enabled Then mskOrgid_To.SetFocus
            End If
            GoTo BEFORE_EXIT
        End If
    End If
   
   
   If Trim$(mskNum_id.Text) <> mConstMachineFormat Then
      If Not Validate_MskDoh_id(mskNum_id) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEquipNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskNum_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtRunning_Num.Text) <> "" Then
      If Not IsNumeric(txtRunning_Num.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRunning.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRunning_Num.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtYearUse.Text) <> "" Then
      If Not IsNumeric(txtYearUse.Text) Or Len(txtYearUse.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYearUse.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYearUse.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
      
   ValidateData = True

'   For Each obj In Me
'      If TypeOf obj Is SmartTextBox Then
'         If Len(Trim$(obj.Text)) > 0 Then
'            ValidateData = True
'            Exit For
'         End If
'      End If
'      If TypeOf obj Is MaskEdBox Then
'         If Len(Trim$(obj.Text)) > 0 Then
'            ValidateData = True
'            Exit For
'         End If
'      End If
'   Next
'
'   If ValidateData = False Then
'      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtEngId_From.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEquipStatus() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_EQUIP_STATUS) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadDataEquipStatus = False

   Call mCArray_EquipStatus.init(CONST_COL_COUNT_EQUIP_STATUS)
   mCArray_EquipStatus.Clear
   
   cboEQ_Status.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstEquipStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   cboEQ_Status.AddItem ""
   mCArray_EquipStatus.Add pData
   For i = 0 To Rowcount - 1
      pData(COL.EQUIP_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL.EQUIP_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      mCArray_EquipStatus.Add pData
      Call cboEQ_Status.AddItem(pData(COL.EQUIP_STATUS_NAME))
   Next i

   LoadDataEquipStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRegion")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim pData() As String
Dim sEng_From As String
Dim sEng_To As String
Dim sEng_LT As String
Dim sOrg_From As String
Dim sOrg_To As String
Dim sOrg_LT As String
Dim sDoh_No As String
Dim sRun As String
Dim sEng_name_eng As String
Dim sCom As String
Dim sEngine As String
Dim sEngine_cur As String
Dim sEng_name_eng_like As String
Dim sCom_like As String
Dim sEngine_like As String
Dim sEngine_cur_like As String
Dim sDoh As String
Dim sStatus As String
Dim sModel As String
Dim sEQ_STATUS As String
Dim sYearUse As String
Dim i As Long, lRows As Long, lCols As Long
Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   LoadData = False

    If UBound(mEngIDFromArray) > 0 Then
        sEng_From = ""
        sEng_To = ""
        sEng_LT = Join(mEngIDFromArray, "|")
    Else
        sEng_From = Trim$(txtEngId_From.Text)
        sEng_To = Trim$(txtEngId_To.Text)
        sEng_LT = ""
    End If
    If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then
        sOrg_From = Format_Org(Trim$(mskOrgid_from.Text), False)
    Else
        sOrg_From = ""
    End If
    If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then
        sOrg_To = Format_Org(Trim$(mskOrgid_To.Text), False)
    Else
        sOrg_To = ""
    End If
    If Trim$(txtOrgid_from.Text) <> "" Then
        sOrg_LT = Replace$(Join(mOrgCodeFromArray, "|"), "-", "")
    Else
        sOrg_LT = ""
    End If
   
   If Trim$(mskNum_id.Text) <> mConstMachineFormat Then
      sDoh_No = Trim$(Replace(mskNum_id.Text, "-", ""))
   Else
      sDoh_No = ""
   End If
   sRun = Trim$(txtRunning_Num.Text)
   sEng_name_eng = ReplaceStarWithPercent(Trim$(txtEng_name_eng.Text), sEng_name_eng_like)
   sCom = ReplaceStarWithPercent(Trim$(txtCom.Text), sCom_like)
   sEngine = ReplaceStarWithPercent(Trim$(txtEngine_num.Text), sEngine_like)
   sEngine_cur = ReplaceStarWithPercent(Trim$(txtEngine_cur_num.Text), sEngine_cur_like)
   
   
   If cboStatus.Text <> "" Then
      Select Case cboStatus.Text
         Case "ทั้งหมด"
            sStatus = ""
         Case "ที่มีอยู่"
            sStatus = "Y"
         Case "จำหน่ายแล้ว"
            sStatus = "D"
      End Select
   Else
      sStatus = ""
   End If
   
   sModel = Trim$(txtModel.Text)
   sEQ_STATUS = mCArray_EquipStatus(cboEQ_Status.listindex + 1, COL.EQUIP_STATUS)
   
   sYearUse = Trim$(txtYearUse.Text)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Len(sEng_From) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", sEng_From) Then GoTo BEFORE_EXIT
   End If
   
   If Len(sEng_To) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", sEng_To) Then GoTo BEFORE_EXIT
   End If
   
   If Len(sEng_LT) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_LT", sEng_LT) Then GoTo BEFORE_EXIT
   End If
   
   If Len(sOrg_From) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", sOrg_From) Then GoTo BEFORE_EXIT
   End If
   
   If Len(sOrg_To) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", sOrg_To) Then GoTo BEFORE_EXIT
   End If
   
   If Len(sOrg_LT) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_LT", sOrg_LT) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sDoh_No) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sRun) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_NUM", sRun) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_NUM_LIKE", sEng_name_eng_like) Then GoTo BEFORE_EXIT
   If Trim$(sEng_name_eng) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "LICENSE_NUM", sEng_name_eng) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "CHASSIS_NUM_LIKE", sCom_like) Then GoTo BEFORE_EXIT
   If Trim$(sCom) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "CHASSIS_NUM", sCom) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "ENGINE_NUM_LIKE", sEngine_like) Then GoTo BEFORE_EXIT
   If Trim$(sEngine) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ENGINE_NUM", sEngine) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "ENGINE_CUR_NUM_LIKE", sEngine_cur_like) Then GoTo BEFORE_EXIT
   If Trim$(sEngine_cur) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ENGINE_CUR_NUM", sEngine_cur) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(BUDGET_EQUIP_TYPE) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sStatus) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sModel) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EN_MODEL", sModel) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sEQ_STATUS) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_STATUS", sEQ_STATUS) Then GoTo BEFORE_EXIT
   End If
   
   If sYearUse <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "YEAR_USE", sYearUse) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "E1_SrhEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   mArray.Clear
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   ReDim pData(CCOL.C_COUNT - 1) As String


   For lRows = 0 To Rowcount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      
      pData(CCOL.C_ORDER_NO) = lRows + 1
      pData(CCOL.C_DOH_NO) = Format_Machine(GetParam(sData, lCols, bEOF))
      pData(CCOL.C_LICENSE_NUM) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_CHASSIS_NUM) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_ENGINE_CUR_NUM) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_ENGINE_NUM) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_EQ_MAKE_NAME) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_EQ_MODEL_NAME) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_ORG_CODE) = Format_Org(GetParam(sData, lCols, bEOF))
      pData(CCOL.C_ORG_NAME) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_RENT_ORG_CODE) = Format_Org(GetParam(sData, lCols, bEOF))
      pData(CCOL.C_RENT_ORG_NAME) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_DISPASAL_DATE) = GetParam(sData, lCols, bEOF)
      If Len(pData(CCOL.C_DISPASAL_DATE)) = 0 Then
         pData(CCOL.C_DISPASAL_DATE) = "มีอยู่"
      Else
         pData(CCOL.C_DISPASAL_DATE) = "จำหน่ายแล้ว"
      End If
      
      pData(CCOL.C_EQ_SET_TYPE_NAME) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_REPL_DOH_NO) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_REPL_DOH_NO) = IIf(pData(CCOL.C_REPL_DOH_NO) <> "", Format_Machine(pData(CCOL.C_REPL_DOH_NO)), "")
      pData(CCOL.C_REPL_DOH_YEAR) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_EQ_STATUS_NAME) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_EQ_TYPE_CODE) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_RENTER_CODE) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_RENTER_NAME) = GetParam(sData, lCols, bEOF)
      pData(CCOL.C_METER) = Format_Number(GetParam(sData, lCols, bEOF), 0)

      mArray.Add pData
   Next lRows
      
   mGridEX.Rebind


   LoadData = True

   Call gSaSc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridDetail, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์ที่อยู่ปัจจุบัน", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์ที่จดทะเบียน", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องจักรกล", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ฯ ต้นสังกัด", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ฯ ผู้ให้เช่า", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้ให้เช่า", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 1, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชุดเครื่องจักรกล", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ทดแทน", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปี ค.ศ. ที่ทดแทน", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเครื่องจักรกล", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักร", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงานผู้เช่า", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานผู้เช่า", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ล่าสุด", 1, jgexAlignRight)

m_TotalWidth = 15

Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth)

Call mArray.init(CCOL.C_COUNT)
Call mGridEX.InitObject(GridDetail, mArray, , True)

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True
GridDetail.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtEngid_To_Change()
On Error GoTo ErrHandle

   txtEngName_to.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_To.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MycmdOrg_idClick(ByRef txt As control, ByRef txtName As control)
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
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sDataOrg As String
Dim aData(1) As String
LoadDataOrg = False

   sDataOrg = Format_Org(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetOrg", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   'Output Data
'   mNew_Org_id = ""
'   mNew_Org_id = gSASc.SASDGetValue(rcode, "ORG_ID")
   txtName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

    Set mOrgCodeFrom = New Dictionary
    mOrgCodeFrom.Add mskOrgid_from.Text, mskOrgid_from.Text
    
   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function Validate_MskDoh_id(ByVal MskEd As MaskEdBox) As Boolean
On Error GoTo ErrHandle
 Dim sFormat As String
 Dim intLenght As Integer
 
   Validate_MskDoh_id = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
      intLenght = 9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
      intLenght = 8
   End If
   
   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < intLenght Then
     Call GetResMsg(0, GetMsg(Invalid_Data, lblEquipNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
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

Private Function ValidateEng_id(ByRef txt As control, ByRef txtName As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEng_id = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If
    
    Dim ids() As String
    Dim idCounter As Long
    
    ids = Split(txt.Text, ",")
    For idCounter = 0 To UBound(ids)
        Dim id As String
        id = ids(idCounter)
        If Not IsNumeric(Trim$(id)) Or Len(Trim$(id)) < 2 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txt.SetFocus
            GoTo BEFORE_EXIT
        End If
    Next

   If Not LoadDataEng_id(txt.Text, sName) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateEng_ids(ByVal engID As String, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle

   ValidateEng_ids = False
   
   If Trim$(engID) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

    If Not IsNumeric(Trim$(engID)) Or Len(Trim$(engID)) < 2 Then
        Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
    End If
   
   ValidateEng_ids = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadDataEng_id = False
   
   sID = Trim$(sEng_id)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblEngId.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function


Private Function OpenSaveFile(Optional ByVal strFileName As String) As Boolean
On Error GoTo ErrHandle


Dim mfsoFile As FileSystemObject
Dim mstrFileName As String
Dim mfGet As file
Dim mtsmFile As TextStream

   OpenSaveFile = False
      
   Set mfsoFile = New FileSystemObject
   If mfsoFile.FileExists(strFileName) Then              ' If this File exists
      Set mfGet = mfsoFile.GetFile(strFileName)        ' Get the file's information
      If mfGet.Attributes And ReadOnly Then                 ' If this file is readonly
         If MsgBox(strFileName & " is Read Only. Would you like to continue?", vbYesNo) = vbNo Then
            GoTo BeforeExit
         End If
         mfGet.Attributes = mfGet.Attributes - ReadOnly
      Else
        ' If MsgBox(strFileName & " already exists. Do you want to replace it?", vbYesNo) = vbNo Then
         '   GoTo BeforeExit
         'End If
      End If
   Else
   End If
   Set mtsmFile = mfsoFile.CreateTextFile(strFileName, True, False)
   OpenSaveFile = True
   
BeforeExit:
   Set mfGet = Nothing
   Set mfsoFile = Nothing
   Exit Function
ErrHandle:
   MsgBox Err.Description & "(" & strFileName & ")", vbCritical
   Set mfsoFile = Nothing
   Set mtsmFile = Nothing
   Set mfGet = Nothing
   Exit Function

   Call gErrhandler.LogError(MODULE_NAME, "OpenSaveFile")
   Err.Raise gErrhandler.LastErrNo, "OpenSaveFile", gErrhandler.LastErrMsg
End Function

Private Sub validate_data_2_Print()
On Error GoTo ErrHandle

   If txtEngId_From.Text <> "" And txtEngId_To.Text = "" Then
      txtEngId_To.Text = txtEngId_From.Text
      txtEngName_to.Text = txtEngName_from.Text
   End If
   If txtOrgName_From.Text <> "" And txtOrgName_To.Text = "" Then
      mskOrgid_To.Text = mskOrgid_from.Text
      txtOrgName_To.Text = txtOrgName_From.Text
     
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validate_data_2_Print")
   Err.Raise gErrhandler.LastErrNo, "validate_data_2_Print", gErrhandler.LastErrMsg
End Sub

Private Sub txtEngine_cur_num_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngine_cur_num_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEngine_num_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngine_num_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRunning_Num_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Num_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearUse_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearUse_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderTxtId(keys As Dictionary, render_opt As Long)
On Error GoTo ErrHandle
    
    Select Case (render_opt)
    Case RENDER_OPT_ENG
        Call renderENG(keys)
    Case RENDER_OPT_ORG
        Call renderORG(keys)
    End Select
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderTxtEngId")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderENG(dict As Dictionary)
On Error GoTo ErrHandle
    Dim ids As String
    ids = renderIds(dict)
    
    If dict.count > 1 Then
        Call renderMultiIdsTxtEngId_From(ids)
    Else
        Call renderSingleIdTxtEngId_From(ids)
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderENG")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderORG(dict As Dictionary)
On Error GoTo ErrHandle
    Dim ids As String
    ids = renderIds(dict)
    
    If dict.count > 1 Then
        Call renderMultiIdsTxtOrgId_From(ids)
    Else
        Call renderSingleIdTxtOrgId_From(ids)
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderORG")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function dictionaryToArray(ByRef dict As Dictionary) As String()
On Error GoTo ErrHandle
    Dim i As Long
    Dim res() As String
    ReDim res(0 To dict.count - 1) As String
    
    For i = 0 To dict.count - 1
        'res(i) = CStr(dict(i + 1))
        res(i) = CStr(dict.Item(dict.keys(i)))
    Next
    dictionaryToArray = res

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dictionaryToArray")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function renderIds(dict As Dictionary) As String
On Error GoTo ErrHandle
    Dim ids As String
    Dim i As Long
    Dim idArr() As String
    
    If (Not dict Is Nothing) And dict.count > 0 Then
        idArr = dictionaryToArray(dict)
        Call modSort.Sort(idArr, LBound(idArr), UBound(idArr))
        ids = ""
        For i = 0 To UBound(idArr)
            ids = ids & idArr(i)
            If i <> UBound(idArr) Then
                ids = ids & ", "
            End If
        Next
        renderIds = ids
    Else
        renderIds = ""
    End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dictionaryToArray")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub renderSingleIdTxtEngId_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle
    Const txtEngId_From_WIDTH As Long = 855
    Const txtEngId_From_LEFT As Long = 1965
    Const txtEngId_From_cmdIn_in_GAP = 45
    Const txtEngId_From_MAXLENGTH = 2
    
    txtEngId_From.Width = txtEngId_From_WIDTH
    txtEngId_From.MaxLength = txtEngId_From_MAXLENGTH
    cmdIn_id.left = txtEngId_From_LEFT + txtEngId_From_WIDTH + _
                                    txtEngId_From_cmdIn_in_GAP
    txtEngId_From.enabled = True
    txtEngName_from.Visible = True
    Label4.Visible = True
    txtEngId_To.Visible = True
    cmdIn_id_to.Visible = True
    txtEngName_to.Visible = True
    txtEngId_From.Text = textToDisplay

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderSingleIdTxtEngId_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderMultiIdsTxtEngId_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle

    Const txtEngId_From_WIDTH As Long = 7855
    Const txtEngId_From_LEFT As Long = 1965
    Const txtEngId_From_cmdIn_in_GAP = 45
    Const txtEngId_From_MAXLENGTH = 115
    
    txtEngId_From.Width = txtEngId_From_WIDTH
    txtEngId_From.MaxLength = txtEngId_From_MAXLENGTH + 3
    cmdIn_id.left = txtEngId_From_LEFT + txtEngId_From_WIDTH + _
                                    txtEngId_From_cmdIn_in_GAP
    txtEngId_From.enabled = False
    txtEngName_from.Visible = False
    Label4.Visible = False
    txtEngId_To.Visible = False
    txtEngId_To.Text = ""
    cmdIn_id_to.Visible = False
    txtEngName_to.Visible = False
    txtEngName_to.Text = ""
    
    If Len(textToDisplay) > txtEngId_From_MAXLENGTH Then
        txtEngId_From.Text = Mid$(textToDisplay, 1, txtEngId_From_MAXLENGTH) & "..."
    Else
        txtEngId_From.Text = textToDisplay
    End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderMultiIdsTxtEngId_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderMultiIdsTxtOrgId_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle

    Const txtEngId_From_WIDTH As Long = 7855
    Const txtEngId_From_LEFT As Long = 1965
    Const txtEngId_From_cmdIn_in_GAP = 45
    Const txtEngId_From_MAXLENGTH = 102

    txtOrgid_from.Width = txtEngId_From_WIDTH
    txtOrgid_from.MaxLength = txtEngId_From_MAXLENGTH + 3
    cmdOrgId_From.left = txtEngId_From_LEFT + txtEngId_From_WIDTH + _
                                    txtEngId_From_cmdIn_in_GAP
    txtOrgid_from.Visible = True
    txtOrgid_from.enabled = False
    mskOrgid_from.Text = gConstOrgFormat
    mskOrgid_from.Visible = False
    txtOrgName_From.Visible = False
    Label5.Visible = False
    mskOrgid_To.Visible = False
    mskOrgid_To.Text = gConstOrgFormat
    cmdOrgId_To.Visible = False
    txtOrgName_To.Visible = False
    txtOrgName_To.Text = ""

    If Len(textToDisplay) > txtEngId_From_MAXLENGTH Then
        txtOrgid_from.Text = Mid$(textToDisplay, 1, txtEngId_From_MAXLENGTH) & "..."
    Else
        txtOrgid_from.Text = textToDisplay
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderMultiIdsTxtOrgId_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderSingleIdTxtOrgId_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle
    Const mskOrgId_From_WIDTH As Long = 855
    Const mskOrgId_From_LEFT As Long = 1965
    Const mskOrgId_From_cmdIn_in_GAP = 45
    Const mskOrgId_From_MAXLENGTH = 6

    mskOrgid_from.Mask = gConstOrg
    mskOrgid_from.Width = mskOrgId_From_WIDTH
    mskOrgid_from.MaxLength = mskOrgId_From_MAXLENGTH
    cmdOrgId_From.left = mskOrgId_From_LEFT + mskOrgId_From_WIDTH + _
                                    mskOrgId_From_cmdIn_in_GAP
    mskOrgid_from.Visible = True
    txtOrgName_From.Visible = True
    Label5.Visible = True
    mskOrgid_To.Visible = True
    cmdOrgId_To.Visible = True
    txtOrgName_To.Visible = True
    txtOrgid_from.Visible = False
    txtOrgid_from.Text = ""
    If textToDisplay <> "" Then
        mskOrgid_from.Text = textToDisplay
    Else
        Call defaultOrgid_from(True)
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderSingleIdTxtOrgId_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub defaultOrgid_from(withKeyDownEvent As Boolean)
On Error GoTo ErrHandle
   Dim lockAfter As Boolean
   Call renderSingleIdTxtOrgId_From(Format_OrgAddress(gUser.ORG_FULLCODE))
   
   If withKeyDownEvent Then
        lockAfter = Not mLock.LockUI
        mLock.UnlockUI
        Call MskOrgid_from_KeyDown(13, 0)
        If lockAfter Then mLock.LockUI
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "defaultOrgid_from")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function Validate_MskOrgAddressS(ByVal orgFullCode As String, Optional isRequired As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
On Error GoTo ErrHandle
    Dim isCodeEQFormat As Boolean
    Validate_MskOrgAddressS = False

    isCodeEQFormat = orgFullCode = gConstOrgAddressFormat
    
    If isCodeEQFormat Then
        If isRequired Then
            Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
        Else
            Validate_MskOrgAddressS = True
            GoTo BEFORE_EXIT
        End If
    End If

    If Len(Replace(Replace(orgFullCode, "-", ""), "_", "")) < 5 Then
        Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
    Else
        Validate_MskOrgAddressS = True
    End If

BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Validate_MskOrgAddress")
    Err.Raise gErrhandler.LastErrNo, "Validate_MskOrgAddress", gErrhandler.LastErrMsg
End Function

Public Function Validate_MskOrgAddress(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
   On Error GoTo ErrHandle
 
   Validate_MskOrgAddress = False
   
   If Not isRequire Then
      If MskEd.Text = gConstOrgAddressFormat Then Validate_MskOrgAddress = True: GoTo BEFORE_EXIT
   Else
      If MskEd.Text = gConstOrgAddressFormat Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < 5 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Validate_MskOrgAddress = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_MskOrgAddress")
   Err.Raise gErrhandler.LastErrNo, "Validate_MskOrgAddress", gErrhandler.LastErrMsg
End Function

Public Property Get EngIDArray() As String()
    EngIDArray = mEngIDFromArray
End Property

Public Property Get OrgCodeArray() As String()
    OrgCodeArray = mOrgCodeFromArray
End Property
