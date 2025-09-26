VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS126 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   11295
   ClientLeft      =   -225
   ClientTop       =   1590
   ClientWidth     =   20250
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   11295
   ScaleWidth      =   20250
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3765
      Index           =   33
      Left            =   11880
      TabIndex        =   371
      Top             =   840
      Width           =   5505
      Begin VB.CommandButton cmdOrg_ID140 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2115
         TabIndex        =   387
         TabStop         =   0   'False
         Top             =   3285
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg_ID140 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2115
         TabIndex        =   383
         TabStop         =   0   'False
         Top             =   2895
         Width           =   375
      End
      Begin VB.CheckBox chkInsurCls 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ภาคสมัครใจ"
         Height          =   195
         Left            =   1470
         TabIndex        =   382
         Top             =   2520
         Width           =   1185
      End
      Begin VB.CheckBox chkInsurLaw 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ภาคบังคับ"
         Height          =   195
         Left            =   1470
         TabIndex        =   381
         Top             =   2280
         Width           =   1065
      End
      Begin VB.ComboBox cboClsInsurType 
         Height          =   315
         Left            =   3015
         TabIndex        =   378
         Top             =   2520
         Width           =   1650
      End
      Begin VB.ComboBox cboTax_Date 
         Height          =   315
         Index           =   2
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   374
         Top             =   1920
         Width           =   1400
      End
      Begin VB.CheckBox chk140 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ทั้งหมด"
         Height          =   195
         Left            =   1470
         TabIndex        =   372
         Top             =   270
         Width           =   1185
      End
      Begin EMS.SmartTextBox txtrecordDesc 
         Height          =   315
         Index           =   0
         Left            =   4290
         TabIndex        =   373
         TabStop         =   0   'False
         Top             =   240
         Visible         =   0   'False
         Width           =   915
         _extentx        =   1614
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":0000
         textfont        =   "frmEMSS126.frx":002C
      End
      Begin GridEX20.GridEX grdData140 
         Height          =   1275
         Left            =   150
         TabIndex        =   375
         Top             =   570
         Width           =   5070
         _ExtentX        =   8943
         _ExtentY        =   2249
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS126.frx":0058
         FormatStyle(2)  =   "frmEMSS126.frx":01B4
         FormatStyle(3)  =   "frmEMSS126.frx":0264
         FormatStyle(4)  =   "frmEMSS126.frx":0318
         FormatStyle(5)  =   "frmEMSS126.frx":03F0
         FormatStyle(6)  =   "frmEMSS126.frx":04A8
         FormatStyle(7)  =   "frmEMSS126.frx":0588
         ImageCount      =   0
         PrinterProperties=   "frmEMSS126.frx":05A8
      End
      Begin MSMask.MaskEdBox mskOrgCode140 
         Height          =   300
         Index           =   0
         Left            =   1455
         TabIndex        =   384
         Top             =   2895
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc140 
         Height          =   315
         Index           =   0
         Left            =   2505
         TabIndex        =   385
         TabStop         =   0   'False
         Top             =   2895
         Width           =   2925
         _extentx        =   5159
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":0780
         textfont        =   "frmEMSS126.frx":07AC
      End
      Begin MSMask.MaskEdBox mskOrgCode140 
         Height          =   300
         Index           =   1
         Left            =   1455
         TabIndex        =   388
         Top             =   3285
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc140 
         Height          =   315
         Index           =   1
         Left            =   2505
         TabIndex        =   389
         TabStop         =   0   'False
         Top             =   3285
         Width           =   2925
         _extentx        =   5159
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":07D8
         textfont        =   "frmEMSS126.frx":0804
      End
      Begin EMS.SmartTextBox txtYear140 
         Height          =   315
         Left            =   3980
         TabIndex        =   391
         Top             =   1920
         Width           =   660
         _extentx        =   1164
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   2642
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":0830
         textfont        =   "frmEMSS126.frx":085C
      End
      Begin VB.Label lblYear140 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปี พ.ศ."
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3430
         TabIndex        =   392
         Top             =   1920
         Width           =   480
      End
      Begin VB.Label Label74 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1200
         TabIndex        =   390
         Top             =   3285
         Width           =   180
      End
      Begin VB.Label Label73 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   330
         TabIndex        =   386
         Top             =   2895
         Width           =   1035
      End
      Begin VB.Label lblInsurType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทกรมธรรม์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   380
         Top             =   2280
         Width           =   1230
      End
      Begin VB.Label lblClsInsurType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ชั้น"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2760
         TabIndex        =   379
         Top             =   2520
         Width           =   225
      End
      Begin VB.Label Label69 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือนที่ครบเวลาคุ้มครอง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   150
         TabIndex        =   377
         Top             =   1920
         Width           =   1695
      End
      Begin VB.Label Label68 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสทะเบียน"
         ForeColor       =   &H00FF0000&
         Height          =   225
         Left            =   540
         TabIndex        =   376
         Top             =   270
         Width           =   915
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2685
      Index           =   4
      Left            =   270
      TabIndex        =   68
      Top             =   3720
      Width           =   5505
      Begin VB.CheckBox chk109 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ทั้งหมด"
         Height          =   195
         Left            =   1470
         TabIndex        =   22
         Top             =   270
         Width           =   1185
      End
      Begin EMS.SmartTextBox txtrecordDesc 
         Height          =   315
         Index           =   1
         Left            =   4080
         TabIndex        =   111
         TabStop         =   0   'False
         Top             =   2130
         Visible         =   0   'False
         Width           =   915
         _extentx        =   1614
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":0888
         textfont        =   "frmEMSS126.frx":08B4
      End
      Begin VB.ComboBox cboTax_Date 
         Height          =   315
         Index           =   1
         Left            =   1470
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   2160
         Width           =   2175
      End
      Begin GridEX20.GridEX grdData109 
         Height          =   1515
         Left            =   150
         TabIndex        =   23
         Top             =   570
         Width           =   5070
         _ExtentX        =   8943
         _ExtentY        =   2672
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS126.frx":08E0
         FormatStyle(2)  =   "frmEMSS126.frx":0A3C
         FormatStyle(3)  =   "frmEMSS126.frx":0AEC
         FormatStyle(4)  =   "frmEMSS126.frx":0BA0
         FormatStyle(5)  =   "frmEMSS126.frx":0C78
         FormatStyle(6)  =   "frmEMSS126.frx":0D30
         FormatStyle(7)  =   "frmEMSS126.frx":0E10
         ImageCount      =   0
         PrinterProperties=   "frmEMSS126.frx":0E30
      End
      Begin VB.Label Label10 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสทะเบียน"
         ForeColor       =   &H00FF0000&
         Height          =   225
         Left            =   540
         TabIndex        =   110
         Top             =   270
         Width           =   915
      End
      Begin VB.Label Label11 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือนที่สิ้นอายุภาษี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   150
         TabIndex        =   87
         Top             =   2160
         Width           =   1305
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSR113, 114,108,"
      Height          =   2835
      Index           =   9
      Left            =   300
      TabIndex        =   72
      Top             =   3450
      Width           =   5505
      Begin VB.CheckBox chk108 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ทั้งหมด"
         Height          =   195
         Left            =   1245
         TabIndex        =   325
         Top             =   840
         Width           =   1185
      End
      Begin VB.CommandButton cmdOrg_ID 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   1860
         TabIndex        =   57
         TabStop         =   0   'False
         Top             =   330
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrg_Desc 
         Height          =   315
         Index           =   0
         Left            =   2280
         TabIndex        =   58
         TabStop         =   0   'False
         Top             =   330
         Width           =   3015
         _extentx        =   5318
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":1008
         textfont        =   "frmEMSS126.frx":1034
      End
      Begin MSMask.MaskEdBox mskOrgid 
         Height          =   300
         Index           =   0
         Left            =   1185
         TabIndex        =   39
         Top             =   330
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin GridEX20.GridEX grdData108 
         Height          =   1515
         Left            =   180
         TabIndex        =   326
         Top             =   1110
         Width           =   5070
         _ExtentX        =   8943
         _ExtentY        =   2672
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS126.frx":1060
         FormatStyle(2)  =   "frmEMSS126.frx":11BC
         FormatStyle(3)  =   "frmEMSS126.frx":126C
         FormatStyle(4)  =   "frmEMSS126.frx":1320
         FormatStyle(5)  =   "frmEMSS126.frx":13F8
         FormatStyle(6)  =   "frmEMSS126.frx":14B0
         FormatStyle(7)  =   "frmEMSS126.frx":1590
         ImageCount      =   0
         PrinterProperties=   "frmEMSS126.frx":15B0
      End
      Begin VB.Label Label54 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสทะเบียน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   270
         TabIndex        =   327
         Top             =   840
         Width           =   870
      End
      Begin VB.Label lblOrg_ID 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   95
         Top             =   330
         Width           =   1035
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSF104"
      Height          =   1905
      Index           =   11
      Left            =   300
      TabIndex        =   98
      Top             =   3180
      Width           =   5475
      Begin EMS.SmartTextBox txtBudgetYr 
         Height          =   315
         Index           =   2
         Left            =   1110
         TabIndex        =   29
         Top             =   300
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   2642
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":1788
         textfont        =   "frmEMSS126.frx":17B4
      End
      Begin VB.CommandButton cmdOrg_ID104 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   1800
         TabIndex        =   61
         TabStop         =   0   'False
         Top             =   1110
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_ID104 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   1800
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   690
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskOrgid104 
         Height          =   300
         Index           =   0
         Left            =   1110
         TabIndex        =   30
         Top             =   690
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc104 
         Height          =   315
         Index           =   0
         Left            =   2130
         TabIndex        =   60
         TabStop         =   0   'False
         Top             =   720
         Width           =   3165
         _extentx        =   5583
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":17E0
         textfont        =   "frmEMSS126.frx":180C
      End
      Begin MSMask.MaskEdBox mskOrgid104 
         Height          =   300
         Index           =   1
         Left            =   1110
         TabIndex        =   31
         Top             =   1110
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc104 
         Height          =   315
         Index           =   1
         Left            =   2130
         TabIndex        =   62
         TabStop         =   0   'False
         Top             =   1110
         Width           =   3165
         _extentx        =   5583
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":1838
         textfont        =   "frmEMSS126.frx":1864
      End
      Begin VB.Label Label19 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   210
         TabIndex        =   108
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   870
         TabIndex        =   100
         Top             =   1140
         Width           =   285
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Left            =   60
         TabIndex        =   99
         Top             =   720
         Width           =   1035
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSR134"
      Height          =   3450
      Index           =   27
      Left            =   300
      TabIndex        =   267
      Top             =   2910
      Width           =   5505
      Begin VB.CommandButton cmdOrg_ID134 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2145
         TabIndex        =   276
         TabStop         =   0   'False
         Top             =   2595
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg_ID134 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2145
         TabIndex        =   275
         TabStop         =   0   'False
         Top             =   2955
         Width           =   375
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   2
         Left            =   2970
         Style           =   2  'Dropdown List
         TabIndex        =   270
         Top             =   2220
         Width           =   1245
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   1
         Left            =   1470
         Style           =   2  'Dropdown List
         TabIndex        =   269
         Top             =   2220
         Width           =   1245
      End
      Begin VB.CheckBox chkAll134 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ทั้งหมด"
         Height          =   195
         Left            =   1530
         TabIndex        =   268
         Top             =   300
         Width           =   1185
      End
      Begin EMS.SmartTextBox txtOrg_Desc134 
         Height          =   315
         Index           =   1
         Left            =   2550
         TabIndex        =   273
         TabStop         =   0   'False
         Top             =   2955
         Width           =   2805
         _extentx        =   4948
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":1890
         textfont        =   "frmEMSS126.frx":18BC
      End
      Begin EMS.SmartTextBox txtOrg_Desc134 
         Height          =   315
         Index           =   0
         Left            =   2550
         TabIndex        =   274
         TabStop         =   0   'False
         Top             =   2595
         Width           =   2805
         _extentx        =   4948
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":18E8
         textfont        =   "frmEMSS126.frx":1914
      End
      Begin MSMask.MaskEdBox mskOrgid134 
         Height          =   300
         Index           =   0
         Left            =   1470
         TabIndex        =   271
         Top             =   2595
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid134 
         Height          =   300
         Index           =   1
         Left            =   1470
         TabIndex        =   272
         Top             =   2955
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin GridEX20.GridEX grdData134 
         Height          =   1515
         Left            =   270
         TabIndex        =   277
         Top             =   585
         Width           =   5070
         _ExtentX        =   8943
         _ExtentY        =   2672
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS126.frx":1940
         FormatStyle(2)  =   "frmEMSS126.frx":1A9C
         FormatStyle(3)  =   "frmEMSS126.frx":1B4C
         FormatStyle(4)  =   "frmEMSS126.frx":1C00
         FormatStyle(5)  =   "frmEMSS126.frx":1CD8
         FormatStyle(6)  =   "frmEMSS126.frx":1D90
         FormatStyle(7)  =   "frmEMSS126.frx":1E70
         ImageCount      =   0
         PrinterProperties=   "frmEMSS126.frx":1E90
      End
      Begin VB.Label lblRegType134 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสทะเบียน "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   540
         TabIndex        =   282
         Top             =   270
         Width           =   915
      End
      Begin VB.Label lblOrgid134 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Left            =   315
         TabIndex        =   281
         Top             =   2610
         Width           =   1095
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Index           =   4
         Left            =   1200
         TabIndex        =   280
         Top             =   2985
         Width           =   180
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Index           =   5
         Left            =   2745
         TabIndex        =   279
         Top             =   2235
         Width           =   240
      End
      Begin VB.Label lblMonth134 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เดือนที่สิ้นอายุภาษี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   278
         Top             =   2235
         Width           =   1275
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSR131"
      Height          =   2310
      Index           =   23
      Left            =   300
      TabIndex        =   215
      Top             =   2670
      Visible         =   0   'False
      Width           =   5445
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   3
         Left            =   4725
         Style           =   1  'Graphical
         TabIndex        =   227
         Top             =   1350
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   2
         Left            =   2700
         Style           =   1  'Graphical
         TabIndex        =   225
         Top             =   1350
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg_ID131 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2250
         TabIndex        =   217
         TabStop         =   0   'False
         Top             =   225
         Width           =   345
      End
      Begin VB.CommandButton cmdOrg_ID131 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2250
         TabIndex        =   216
         TabStop         =   0   'False
         Top             =   600
         Width           =   345
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   1530
         Style           =   2  'Dropdown List
         TabIndex        =   229
         Top             =   1755
         Width           =   1590
      End
      Begin EMS.SmartTextBox txtOrg_Desc131 
         Height          =   315
         Index           =   1
         Left            =   2610
         TabIndex        =   218
         TabStop         =   0   'False
         Top             =   600
         Width           =   2490
         _extentx        =   4392
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2068
         textfont        =   "frmEMSS126.frx":2094
      End
      Begin MSMask.MaskEdBox mskOrgid131 
         Height          =   300
         Index           =   1
         Left            =   1530
         TabIndex        =   221
         Top             =   600
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc131 
         Height          =   315
         Index           =   0
         Left            =   2610
         TabIndex        =   219
         TabStop         =   0   'False
         Top             =   225
         Width           =   2490
         _extentx        =   4392
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":20C0
         textfont        =   "frmEMSS126.frx":20EC
      End
      Begin MSMask.MaskEdBox mskOrgid131 
         Height          =   300
         Index           =   0
         Left            =   1530
         TabIndex        =   220
         Top             =   225
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   1530
         TabIndex        =   224
         Top             =   1350
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   3
         Left            =   3540
         TabIndex        =   226
         Top             =   1350
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEN_From 
         Height          =   315
         Left            =   1545
         TabIndex        =   222
         Top             =   970
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2118
         textfont        =   "frmEMSS126.frx":2144
      End
      Begin EMS.SmartTextBox txtEN_To 
         Height          =   315
         Left            =   2745
         TabIndex        =   223
         Top             =   970
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2170
         textfont        =   "frmEMSS126.frx":219C
      End
      Begin VB.Label Label55 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3060
         TabIndex        =   235
         Top             =   1350
         Width           =   315
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่คุ้มครอง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   540
         TabIndex        =   234
         Top             =   1350
         Width           =   885
      End
      Begin VB.Label lblOrgid131 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯต้นสังกัด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   9
         Left            =   390
         TabIndex        =   233
         Top             =   225
         Width           =   1035
      End
      Begin VB.Label Label67 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   5
         Left            =   1245
         TabIndex        =   232
         Top             =   630
         Width           =   180
      End
      Begin VB.Label lblEN 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   225
         TabIndex        =   231
         Top             =   970
         Width           =   1245
      End
      Begin VB.Label Label58 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2415
         TabIndex        =   230
         Top             =   970
         Width           =   315
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   960
         TabIndex        =   228
         Top             =   1755
         Width           =   465
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSR136"
      Height          =   3270
      Index           =   30
      Left            =   300
      TabIndex        =   295
      Top             =   2430
      Visible         =   0   'False
      Width           =   5505
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   6
         Left            =   1530
         Style           =   2  'Dropdown List
         TabIndex        =   298
         Top             =   1020
         Width           =   1575
      End
      Begin VB.CommandButton cmdOrg_ID136 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2250
         TabIndex        =   300
         TabStop         =   0   'False
         Top             =   1365
         Width           =   345
      End
      Begin VB.CommandButton cmdOrg_ID136 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2250
         TabIndex        =   302
         TabStop         =   0   'False
         Top             =   1740
         Width           =   345
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   3
         Left            =   1530
         Style           =   2  'Dropdown List
         TabIndex        =   297
         Top             =   660
         Width           =   1575
      End
      Begin VB.CommandButton cmdOrg_ID136 
         Caption         =   "..."
         Height          =   300
         Index           =   2
         Left            =   2250
         TabIndex        =   304
         TabStop         =   0   'False
         Top             =   2115
         Width           =   345
      End
      Begin VB.CommandButton cmdOrg_ID136 
         Caption         =   "..."
         Height          =   300
         Index           =   3
         Left            =   2250
         TabIndex        =   306
         TabStop         =   0   'False
         Top             =   2490
         Width           =   345
      End
      Begin EMS.SmartTextBox txtOrg_Desc136 
         Height          =   315
         Index           =   1
         Left            =   2610
         TabIndex        =   307
         TabStop         =   0   'False
         Top             =   1740
         Width           =   2490
         _extentx        =   4392
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":21C8
         textfont        =   "frmEMSS126.frx":21F4
      End
      Begin MSMask.MaskEdBox mskOrgid136 
         Height          =   300
         Index           =   1
         Left            =   1530
         TabIndex        =   301
         Top             =   1740
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc136 
         Height          =   315
         Index           =   0
         Left            =   2610
         TabIndex        =   308
         TabStop         =   0   'False
         Top             =   1350
         Width           =   2490
         _extentx        =   4392
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2220
         textfont        =   "frmEMSS126.frx":224C
      End
      Begin MSMask.MaskEdBox mskOrgid136 
         Height          =   300
         Index           =   0
         Left            =   1530
         TabIndex        =   299
         Top             =   1365
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc136 
         Height          =   315
         Index           =   3
         Left            =   2610
         TabIndex        =   309
         TabStop         =   0   'False
         Top             =   2490
         Width           =   2490
         _extentx        =   4392
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2278
         textfont        =   "frmEMSS126.frx":22A4
      End
      Begin MSMask.MaskEdBox mskOrgid136 
         Height          =   300
         Index           =   3
         Left            =   1530
         TabIndex        =   305
         Top             =   2490
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc136 
         Height          =   315
         Index           =   2
         Left            =   2610
         TabIndex        =   310
         TabStop         =   0   'False
         Top             =   2115
         Width           =   2490
         _extentx        =   4392
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":22D0
         textfont        =   "frmEMSS126.frx":22FC
      End
      Begin MSMask.MaskEdBox mskOrgid136 
         Height          =   300
         Index           =   2
         Left            =   1530
         TabIndex        =   303
         Top             =   2115
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtYear136 
         Height          =   315
         Left            =   1530
         TabIndex        =   296
         Top             =   300
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2328
         textfont        =   "frmEMSS126.frx":2354
      End
      Begin VB.Label lblMonth136To 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1245
         TabIndex        =   353
         Top             =   1050
         Width           =   180
      End
      Begin VB.Label lblYear136 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   555
         TabIndex        =   316
         Top             =   360
         Width           =   870
      End
      Begin VB.Label lblFrom_ORG 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯผู้ส่ง"
         Height          =   195
         Index           =   10
         Left            =   720
         TabIndex        =   315
         Top             =   1365
         Width           =   705
      End
      Begin VB.Label Label67 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   6
         Left            =   1245
         TabIndex        =   314
         Top             =   1770
         Width           =   180
      End
      Begin VB.Label lblMonth136 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือนที่ส่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   765
         TabIndex        =   313
         Top             =   690
         Width           =   660
      End
      Begin VB.Label lblOrg_ID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯผู้รับ"
         Height          =   195
         Index           =   11
         Left            =   690
         TabIndex        =   312
         Top             =   2115
         Width           =   735
      End
      Begin VB.Label Label67 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   7
         Left            =   1245
         TabIndex        =   311
         Top             =   2490
         Width           =   180
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSR105"
      Height          =   2715
      Index           =   12
      Left            =   300
      TabIndex        =   102
      Top             =   2190
      Width           =   5505
      Begin VB.CommandButton cmdOrg_ID 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2250
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   1110
         Width           =   345
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   5
         Left            =   3150
         TabIndex        =   47
         Text            =   "cboMonth"
         Top             =   1860
         Width           =   1335
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   4
         Left            =   1530
         TabIndex        =   46
         Text            =   "cboMonth"
         Top             =   1860
         Width           =   1335
      End
      Begin VB.ComboBox cboEcoLife105 
         Height          =   315
         Left            =   1530
         Style           =   2  'Dropdown List
         TabIndex        =   48
         Top             =   2250
         Width           =   2925
      End
      Begin EMS.SmartTextBox txtEN_idfrom 
         Height          =   315
         Index           =   1
         Left            =   1530
         TabIndex        =   44
         Top             =   1470
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2380
         textfont        =   "frmEMSS126.frx":23AC
      End
      Begin EMS.SmartTextBox txtBudgetYr 
         Height          =   315
         Index           =   1
         Left            =   1530
         TabIndex        =   40
         Top             =   330
         Width           =   735
         _extentx        =   1296
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":23D8
         textfont        =   "frmEMSS126.frx":2404
      End
      Begin EMS.SmartTextBox txtEN_idto 
         Height          =   315
         Index           =   1
         Left            =   2610
         TabIndex        =   45
         Top             =   1470
         Width           =   735
         _extentx        =   1296
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2430
         textfont        =   "frmEMSS126.frx":245C
      End
      Begin EMS.SmartTextBox txtOrg_Desc 
         Height          =   315
         Index           =   2
         Left            =   2610
         TabIndex        =   104
         TabStop         =   0   'False
         Top             =   720
         Width           =   2685
         _extentx        =   4736
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2488
         textfont        =   "frmEMSS126.frx":24B4
      End
      Begin VB.CommandButton cmdOrg_ID 
         Caption         =   "..."
         Height          =   300
         Index           =   2
         Left            =   2250
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   720
         Width           =   345
      End
      Begin MSMask.MaskEdBox mskOrgid 
         Height          =   300
         Index           =   2
         Left            =   1530
         TabIndex        =   41
         Top             =   690
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc 
         Height          =   315
         Index           =   1
         Left            =   2610
         TabIndex        =   330
         TabStop         =   0   'False
         Top             =   1110
         Width           =   2685
         _extentx        =   4736
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":24E0
         textfont        =   "frmEMSS126.frx":250C
      End
      Begin MSMask.MaskEdBox mskOrgid 
         Height          =   300
         Index           =   1
         Left            =   1530
         TabIndex        =   43
         Top             =   1110
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label59 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1170
         TabIndex        =   331
         Top             =   1140
         Width           =   315
      End
      Begin VB.Label lblMonth105 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือน"
         Height          =   195
         Left            =   1095
         TabIndex        =   319
         Top             =   1890
         Width           =   390
      End
      Begin VB.Label Label61 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2880
         TabIndex        =   318
         Top             =   1890
         Width           =   180
      End
      Begin VB.Label lblEcoLife105 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "อายุการใช้งาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   480
         TabIndex        =   317
         Top             =   2235
         Width           =   1005
      End
      Begin VB.Label Label9 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2340
         TabIndex        =   107
         Top             =   1500
         Width           =   315
      End
      Begin VB.Label Label8 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   270
         TabIndex        =   106
         Top             =   1500
         Width           =   1215
      End
      Begin VB.Label Label4 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   630
         TabIndex        =   105
         Top             =   360
         Width           =   855
      End
      Begin VB.Label lblOrg_ID 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัดจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   103
         Top             =   750
         Width           =   1305
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSR130"
      Height          =   2535
      Index           =   22
      Left            =   300
      TabIndex        =   196
      Top             =   1920
      Visible         =   0   'False
      Width           =   5505
      Begin VB.ComboBox cboLock 
         Height          =   315
         ItemData        =   "frmEMSS126.frx":2538
         Left            =   2310
         List            =   "frmEMSS126.frx":253A
         Style           =   2  'Dropdown List
         TabIndex        =   200
         Top             =   840
         Width           =   1695
      End
      Begin VB.CommandButton cmdOrg_ID130 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2250
         TabIndex        =   198
         TabStop         =   0   'False
         Top             =   1995
         Width           =   345
      End
      Begin VB.CommandButton cmdOrg_ID130 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2250
         TabIndex        =   197
         TabStop         =   0   'False
         Top             =   1620
         Width           =   345
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   2700
         Style           =   1  'Graphical
         TabIndex        =   202
         Top             =   1215
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   4725
         Style           =   1  'Graphical
         TabIndex        =   204
         Top             =   1215
         Width           =   375
      End
      Begin EMS.SmartTextBox txtYear130 
         Height          =   315
         Left            =   1530
         TabIndex        =   199
         Top             =   360
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":253C
         textfont        =   "frmEMSS126.frx":2568
      End
      Begin EMS.SmartTextBox txtOrg_Desc130 
         Height          =   315
         Index           =   1
         Left            =   2610
         TabIndex        =   207
         TabStop         =   0   'False
         Top             =   1995
         Width           =   2490
         _extentx        =   4392
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2594
         textfont        =   "frmEMSS126.frx":25C0
      End
      Begin MSMask.MaskEdBox mskOrgid130 
         Height          =   300
         Index           =   1
         Left            =   1530
         TabIndex        =   206
         Top             =   1995
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_Desc130 
         Height          =   315
         Index           =   0
         Left            =   2610
         TabIndex        =   208
         TabStop         =   0   'False
         Top             =   1620
         Width           =   2490
         _extentx        =   4392
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":25EC
         textfont        =   "frmEMSS126.frx":2618
      End
      Begin MSMask.MaskEdBox mskOrgid130 
         Height          =   300
         Index           =   0
         Left            =   1530
         TabIndex        =   205
         Top             =   1620
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1530
         TabIndex        =   201
         Top             =   1215
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3540
         TabIndex        =   203
         Top             =   1215
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblYear130 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   600
         TabIndex        =   214
         Top             =   420
         Width           =   855
      End
      Begin VB.Label lblLock 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "สาเหตุการ Lock เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   213
         Top             =   840
         Width           =   2085
      End
      Begin VB.Label Label67 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   4
         Left            =   1245
         TabIndex        =   212
         Top             =   2025
         Width           =   180
      End
      Begin VB.Label lblOrgid130 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Index           =   8
         Left            =   330
         TabIndex        =   211
         Top             =   1620
         Width           =   1095
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   1110
         TabIndex        =   210
         Top             =   1215
         Width           =   315
      End
      Begin VB.Label Label53 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3060
         TabIndex        =   209
         Top             =   1215
         Width           =   315
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSR139"
      Height          =   2535
      Index           =   32
      Left            =   300
      TabIndex        =   354
      Top             =   1680
      Visible         =   0   'False
      Width           =   5505
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   7
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   364
         Top             =   1350
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   6
         Left            =   2670
         Style           =   1  'Graphical
         TabIndex        =   362
         Top             =   1350
         Width           =   375
      End
      Begin VB.ComboBox cboStopUse 
         Height          =   315
         ItemData        =   "frmEMSS126.frx":2644
         Left            =   1440
         List            =   "frmEMSS126.frx":2646
         Style           =   2  'Dropdown List
         TabIndex        =   356
         Top             =   450
         Width           =   1695
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   5
         Left            =   4680
         Style           =   1  'Graphical
         TabIndex        =   360
         Top             =   900
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   4
         Left            =   2670
         Style           =   1  'Graphical
         TabIndex        =   358
         Top             =   900
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   4
         Left            =   1440
         TabIndex        =   357
         Top             =   900
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   5
         Left            =   3450
         TabIndex        =   359
         Top             =   900
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   6
         Left            =   1440
         TabIndex        =   361
         Top             =   1350
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   7
         Left            =   3450
         TabIndex        =   363
         Top             =   1350
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label63 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3180
         TabIndex        =   368
         Top             =   1380
         Width           =   195
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "วันที่หยุดใช้ "
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   540
         TabIndex        =   367
         Top             =   1380
         Width           =   870
      End
      Begin VB.Label Label62 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "สถานะ "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   885
         TabIndex        =   366
         Top             =   510
         Width           =   510
      End
      Begin VB.Label Label60 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3180
         TabIndex        =   365
         Top             =   930
         Width           =   195
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "วันที่จำหน่าย "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   465
         TabIndex        =   355
         Top             =   930
         Width           =   930
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSR127"
      Height          =   1935
      Index           =   19
      Left            =   300
      TabIndex        =   167
      Top             =   1440
      Width           =   5505
      Begin VB.ComboBox cboBudgetEquipType127 
         Height          =   315
         Left            =   1380
         Style           =   2  'Dropdown List
         TabIndex        =   175
         Top             =   1470
         Width           =   1995
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   0
         Left            =   2850
         Style           =   2  'Dropdown List
         TabIndex        =   169
         Top             =   300
         Width           =   1995
      End
      Begin EMS.SmartTextBox txtBudgetYr_new 
         Height          =   315
         Left            =   1380
         TabIndex        =   168
         Top             =   300
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2648
         textfont        =   "frmEMSS126.frx":2674
      End
      Begin VB.CommandButton cmdOrg_ID 
         Caption         =   "..."
         Height          =   300
         Index           =   4
         Left            =   2100
         TabIndex        =   171
         TabStop         =   0   'False
         Top             =   690
         Width           =   345
      End
      Begin MSMask.MaskEdBox mskOrgid 
         Height          =   300
         Index           =   4
         Left            =   1380
         TabIndex        =   170
         Top             =   690
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEN_idfrom_new 
         Height          =   315
         Left            =   1380
         TabIndex        =   173
         Top             =   1080
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":26A0
         textfont        =   "frmEMSS126.frx":26CC
      End
      Begin EMS.SmartTextBox txtEN_idto_new 
         Height          =   315
         Left            =   2460
         TabIndex        =   174
         Top             =   1080
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":26F8
         textfont        =   "frmEMSS126.frx":2724
      End
      Begin EMS.SmartTextBox txtOrg_Desc 
         Height          =   315
         Index           =   4
         Left            =   2460
         TabIndex        =   172
         TabStop         =   0   'False
         Top             =   690
         Width           =   2355
         _extentx        =   4154
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2750
         textfont        =   "frmEMSS126.frx":277C
      End
      Begin VB.Label Label46 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   510
         TabIndex        =   193
         Top             =   1530
         Width           =   915
      End
      Begin VB.Label Label42 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2430
         TabIndex        =   180
         Top             =   360
         Width           =   465
      End
      Begin VB.Label lblOrg_ID 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Index           =   3
         Left            =   270
         TabIndex        =   179
         Top             =   750
         Width           =   1035
      End
      Begin VB.Label Label39 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   450
         TabIndex        =   178
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label38 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   150
         TabIndex        =   177
         Top             =   1140
         Width           =   1215
      End
      Begin VB.Label Label32 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   0
         Left            =   2220
         TabIndex        =   176
         Top             =   1140
         Width           =   315
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1245
      Index           =   8
      Left            =   8310
      TabIndex        =   241
      Top             =   5160
      Width           =   5505
      Begin VB.ComboBox cboBgType 
         Height          =   315
         Left            =   1890
         Style           =   2  'Dropdown List
         TabIndex        =   370
         Top             =   780
         Width           =   3015
      End
      Begin VB.ComboBox cboOrgTask 
         Height          =   315
         Left            =   1050
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   405
         Width           =   2085
      End
      Begin VB.OptionButton optIn 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เครื่องจักรให้เช่า"
         Height          =   315
         Left            =   120
         TabIndex        =   5
         Top             =   0
         Width           =   1695
      End
      Begin VB.OptionButton optOut 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เครื่องจักรสนับสนุน"
         Height          =   315
         Left            =   1920
         TabIndex        =   6
         Top             =   30
         Width           =   1830
      End
      Begin VB.Label Label66 
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทเงินเครื่องจักรกล"
         Height          =   195
         Left            =   60
         TabIndex        =   369
         Top             =   840
         Width           =   1755
      End
      Begin VB.Label Label72 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   242
         Top             =   465
         Width           =   825
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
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
      Height          =   855
      Index           =   24
      Left            =   6840
      TabIndex        =   236
      Top             =   7080
      Width           =   5505
      Begin VB.ComboBox cboMonth103 
         Height          =   315
         Left            =   3045
         TabIndex        =   238
         Top             =   330
         Width           =   1665
      End
      Begin EMS.SmartTextBox txtBudgetYearR103 
         Height          =   315
         Left            =   1470
         TabIndex        =   237
         Top             =   330
         Width           =   975
         _extentx        =   1720
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   16777215
         inputstyle      =   1
         maxlength       =   0
         maxvalue        =   2642
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":27A8
         textfont        =   "frmEMSS126.frx":27D4
      End
      Begin VB.Label Label64 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2550
         TabIndex        =   240
         Top             =   330
         Width           =   390
      End
      Begin VB.Label Label65 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   300
         TabIndex        =   239
         Top             =   330
         Width           =   1095
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "EMSR135"
      Height          =   1035
      Index           =   29
      Left            =   5820
      TabIndex        =   291
      Top             =   1290
      Width           =   5445
      Begin VB.CommandButton cmdDOH135 
         Caption         =   "..."
         Height          =   300
         Left            =   3900
         Style           =   1  'Graphical
         TabIndex        =   292
         TabStop         =   0   'False
         Top             =   420
         Width           =   345
      End
      Begin MSMask.MaskEdBox mskDOH135 
         Height          =   300
         Left            =   2130
         TabIndex        =   293
         Top             =   420
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         PromptInclude   =   0   'False
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDOH135 
         BackColor       =   &H00C0FFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   480
         TabIndex        =   294
         Top             =   450
         Width           =   1575
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4095
      Index           =   15
      Left            =   3150
      TabIndex        =   120
      Top             =   6840
      Width           =   5505
      Begin VB.OptionButton OptType126 
         BackColor       =   &H00C0FFFF&
         Caption         =   "สถานะเครื่องจักร"
         Height          =   345
         Index           =   1
         Left            =   3720
         TabIndex        =   341
         Top             =   360
         Width           =   1575
      End
      Begin VB.OptionButton OptType126 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ดัชนีสภาพ"
         Height          =   345
         Index           =   0
         Left            =   1530
         TabIndex        =   340
         Top             =   330
         Value           =   -1  'True
         Width           =   1155
      End
      Begin VB.Frame fraReportType 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   1500
         TabIndex        =   132
         Top             =   600
         Width           =   3780
         Begin VB.OptionButton OptOrder126 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ตามหมายเลขเครื่องจักรกล"
            Height          =   315
            Index           =   0
            Left            =   30
            TabIndex        =   342
            Top             =   150
            Value           =   -1  'True
            Width           =   2160
         End
         Begin VB.OptionButton OptOrder126 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ตามหน่วยงาน"
            Height          =   315
            Index           =   1
            Left            =   2235
            TabIndex        =   343
            Top             =   165
            Width           =   1350
         End
      End
      Begin EMS.SmartTextBox txtDescOrg126 
         Height          =   315
         Index           =   0
         Left            =   2730
         TabIndex        =   128
         Top             =   2640
         Width           =   2295
         _extentx        =   4048
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2800
         textfont        =   "frmEMSS126.frx":282C
      End
      Begin VB.CommandButton cmdOrg_ID126 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2370
         TabIndex        =   352
         TabStop         =   0   'False
         Top             =   3120
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_ID126 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2340
         TabIndex        =   350
         TabStop         =   0   'False
         Top             =   2640
         Width           =   315
      End
      Begin EMS.SmartTextBox txtYear126 
         Height          =   315
         Left            =   1620
         TabIndex        =   344
         Top             =   1200
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2858
         textfont        =   "frmEMSS126.frx":2884
      End
      Begin EMS.SmartTextBox txtEq_Type126 
         Height          =   315
         Index           =   1
         Left            =   2730
         TabIndex        =   348
         Top             =   2160
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":28B0
         textfont        =   "frmEMSS126.frx":28DC
      End
      Begin EMS.SmartTextBox txtEq_Type126 
         Height          =   315
         Index           =   0
         Left            =   1620
         TabIndex        =   347
         Top             =   2160
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2908
         textfont        =   "frmEMSS126.frx":2934
      End
      Begin EMS.SmartTextBox txtEq_ind126 
         Height          =   315
         Index           =   1
         Left            =   2730
         TabIndex        =   346
         Top             =   1680
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   1
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2960
         textfont        =   "frmEMSS126.frx":298C
      End
      Begin EMS.SmartTextBox txtEq_ind126 
         Height          =   315
         Index           =   0
         Left            =   1620
         TabIndex        =   345
         Top             =   1680
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   1
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":29B8
         textfont        =   "frmEMSS126.frx":29E4
      End
      Begin MSMask.MaskEdBox mskOrgid126 
         Height          =   300
         Index           =   0
         Left            =   1620
         TabIndex        =   349
         Top             =   2640
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid126 
         Height          =   300
         Index           =   1
         Left            =   1620
         TabIndex        =   351
         Top             =   3120
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDescOrg126 
         Height          =   315
         Index           =   1
         Left            =   2730
         TabIndex        =   129
         Top             =   3120
         Width           =   2295
         _extentx        =   4048
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2A10
         textfont        =   "frmEMSS126.frx":2A3C
      End
      Begin VB.Label Label28 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทข้อมูล"
         Height          =   195
         Left            =   420
         TabIndex        =   131
         Top             =   390
         Width           =   945
      End
      Begin VB.Label Label27 
         BackColor       =   &H00C0FFFF&
         Caption         =   "การเรียง"
         Height          =   195
         Left            =   720
         TabIndex        =   130
         Top             =   780
         Width           =   795
      End
      Begin VB.Label Label26 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   1260
         TabIndex        =   127
         Top             =   3150
         Width           =   285
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Left            =   450
         TabIndex        =   126
         Top             =   2640
         Width           =   1035
      End
      Begin VB.Label Label24 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2430
         TabIndex        =   125
         Top             =   2190
         Width           =   315
      End
      Begin VB.Label Label23 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2430
         TabIndex        =   124
         Top             =   1710
         Width           =   315
      End
      Begin VB.Label Label22 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   300
         TabIndex        =   123
         Top             =   2160
         Width           =   1245
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสสภาพดัชนี"
         Height          =   195
         Left            =   210
         TabIndex        =   122
         Top             =   1710
         Width           =   1245
      End
      Begin VB.Label Label17 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   570
         TabIndex        =   121
         Top             =   1260
         Width           =   855
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1635
      Index           =   21
      Left            =   0
      TabIndex        =   187
      Top             =   8400
      Width           =   5505
      Begin VB.ComboBox cboBudgetEquipType129 
         Height          =   315
         Left            =   1290
         Style           =   2  'Dropdown List
         TabIndex        =   192
         Top             =   1110
         Width           =   1995
      End
      Begin EMS.SmartTextBox txtDescOrg129 
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   750
         Width           =   2685
         _extentx        =   4736
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2A68
         textfont        =   "frmEMSS126.frx":2A94
      End
      Begin EMS.SmartTextBox txtDescOrg129 
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   390
         Width           =   2685
         _extentx        =   4736
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2AC0
         textfont        =   "frmEMSS126.frx":2AEC
      End
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2040
         TabIndex        =   189
         TabStop         =   0   'False
         Top             =   390
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2040
         TabIndex        =   188
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskOrgid129 
         Height          =   300
         Index           =   0
         Left            =   1320
         TabIndex        =   190
         Top             =   390
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid129 
         Height          =   300
         Index           =   1
         Left            =   1320
         TabIndex        =   191
         Top             =   750
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label48 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   390
         TabIndex        =   195
         Top             =   1140
         Width           =   825
      End
      Begin VB.Label Label45 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Left            =   210
         TabIndex        =   3
         Top             =   420
         Width           =   1035
      End
      Begin VB.Label Label44 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   1020
         TabIndex        =   4
         Top             =   780
         Width           =   180
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1635
      Index           =   20
      Left            =   7950
      TabIndex        =   181
      Top             =   8160
      Width           =   5505
      Begin VB.ComboBox cboBudgetEquipType128 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   186
         Top             =   900
         Width           =   1995
      End
      Begin EMS.SmartTextBox txtEqTypeCode20_From 
         Height          =   315
         Left            =   1920
         TabIndex        =   184
         Top             =   510
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   16777215
         maxlength       =   2
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2B18
         textfont        =   "frmEMSS126.frx":2B44
      End
      Begin EMS.SmartTextBox txtEqTypeCode20_To 
         Height          =   315
         Left            =   2970
         TabIndex        =   185
         Top             =   510
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2B70
         textfont        =   "frmEMSS126.frx":2B9C
      End
      Begin VB.Label Label47 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1050
         TabIndex        =   194
         Top             =   900
         Width           =   915
      End
      Begin VB.Label Label821 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   680
         TabIndex        =   183
         Top             =   510
         Width           =   1215
      End
      Begin VB.Label Label43 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2750
         TabIndex        =   182
         Top             =   510
         Width           =   315
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2595
      Index           =   16
      Left            =   7140
      TabIndex        =   133
      Top             =   7080
      Width           =   5505
      Begin EMS.SmartTextBox txtDescOrg124 
         Height          =   315
         Index           =   1
         Left            =   2700
         TabIndex        =   146
         TabStop         =   0   'False
         Top             =   1920
         Width           =   2535
         _extentx        =   4471
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2BC8
         textfont        =   "frmEMSS126.frx":2BF4
      End
      Begin EMS.SmartTextBox txtDescOrg124 
         Height          =   315
         Index           =   0
         Left            =   2700
         TabIndex        =   145
         TabStop         =   0   'False
         Top             =   1500
         Width           =   2535
         _extentx        =   4471
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2C20
         textfont        =   "frmEMSS126.frx":2C4C
      End
      Begin EMS.SmartTextBox txtYear124 
         Height          =   315
         Left            =   1590
         TabIndex        =   136
         Top             =   1050
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2C78
         textfont        =   "frmEMSS126.frx":2CA4
      End
      Begin VB.CommandButton cmdOrg_ID124 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2310
         TabIndex        =   144
         TabStop         =   0   'False
         Top             =   1920
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_ID124 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2310
         TabIndex        =   143
         TabStop         =   0   'False
         Top             =   1500
         Width           =   315
      End
      Begin VB.OptionButton OptType124 
         BackColor       =   &H00C0FFFF&
         Caption         =   "สภาพดัชนี"
         Height          =   345
         Index           =   0
         Left            =   1590
         TabIndex        =   134
         Top             =   540
         Value           =   -1  'True
         Width           =   1155
      End
      Begin VB.OptionButton OptType124 
         BackColor       =   &H00C0FFFF&
         Caption         =   "สถานะเครื่องจักร"
         Height          =   345
         Index           =   1
         Left            =   3060
         TabIndex        =   135
         Top             =   540
         Width           =   1515
      End
      Begin MSMask.MaskEdBox mskOrgid124 
         Height          =   300
         Index           =   0
         Left            =   1590
         TabIndex        =   137
         Top             =   1500
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid124 
         Height          =   300
         Index           =   1
         Left            =   1590
         TabIndex        =   138
         Top             =   1920
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   1260
         TabIndex        =   142
         Top             =   1950
         Width           =   180
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Left            =   450
         TabIndex        =   141
         Top             =   1560
         Width           =   1035
      End
      Begin VB.Label Label30 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   600
         TabIndex        =   140
         Top             =   1080
         Width           =   915
      End
      Begin VB.Label Label29 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทข้อมูล"
         Height          =   225
         Left            =   330
         TabIndex        =   139
         Top             =   570
         Width           =   945
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2685
      Index           =   17
      Left            =   7200
      TabIndex        =   147
      Top             =   7440
      Width           =   5505
      Begin VB.CommandButton cmdOrg_ID123 
         Caption         =   "..."
         Height          =   300
         Left            =   2205
         TabIndex        =   155
         TabStop         =   0   'False
         Top             =   1965
         Width           =   315
      End
      Begin VB.OptionButton OptType123 
         BackColor       =   &H00C0FFFF&
         Caption         =   "สถานะเครื่องจักร"
         Height          =   345
         Index           =   1
         Left            =   3000
         TabIndex        =   149
         Top             =   495
         Width           =   1515
      End
      Begin VB.OptionButton OptType123 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ดัชนีสภาพ"
         Height          =   345
         Index           =   0
         Left            =   1530
         TabIndex        =   148
         Top             =   495
         Value           =   -1  'True
         Width           =   1155
      End
      Begin EMS.SmartTextBox txtBudgetYr123 
         Height          =   315
         Left            =   1485
         TabIndex        =   151
         Top             =   975
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2CD0
         textfont        =   "frmEMSS126.frx":2CFC
      End
      Begin MSMask.MaskEdBox mskOrgid123 
         Height          =   300
         Left            =   1485
         TabIndex        =   154
         Top             =   1965
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDescOrg123 
         Height          =   315
         Left            =   2580
         TabIndex        =   158
         TabStop         =   0   'False
         Top             =   1965
         Width           =   2295
         _extentx        =   4048
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2D28
         textfont        =   "frmEMSS126.frx":2D54
      End
      Begin EMS.SmartTextBox txtEq_Type123 
         Height          =   315
         Index           =   0
         Left            =   1485
         TabIndex        =   152
         Top             =   1470
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2D80
         textfont        =   "frmEMSS126.frx":2DAC
      End
      Begin EMS.SmartTextBox txtEq_Type123 
         Height          =   315
         Index           =   1
         Left            =   2580
         TabIndex        =   153
         Top             =   1470
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":2DD8
         textfont        =   "frmEMSS126.frx":2E04
      End
      Begin VB.Label Label37 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2295
         TabIndex        =   160
         Top             =   1515
         Width           =   315
      End
      Begin VB.Label lblEN_id123 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   150
         TabIndex        =   159
         Top             =   1515
         Width           =   1200
      End
      Begin VB.Label Label36 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   480
         TabIndex        =   157
         Top             =   1005
         Width           =   915
      End
      Begin VB.Label Label35 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Left            =   330
         TabIndex        =   156
         Top             =   2010
         Width           =   1035
      End
      Begin VB.Label Label31 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทข้อมูล"
         Height          =   225
         Left            =   270
         TabIndex        =   150
         Top             =   525
         Width           =   945
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2985
      Index           =   5
      Left            =   360
      TabIndex        =   69
      Top             =   7800
      Width           =   5505
      Begin VB.CommandButton cmdOrg_ID111 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   1980
         TabIndex        =   334
         TabStop         =   0   'False
         Top             =   2550
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg_ID111 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   1980
         TabIndex        =   333
         TabStop         =   0   'False
         Top             =   2190
         Width           =   375
      End
      Begin VB.CheckBox chk111 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ทั้งหมด"
         Height          =   195
         Left            =   1470
         TabIndex        =   328
         Top             =   270
         Width           =   1185
      End
      Begin GridEX20.GridEX grdData111 
         Height          =   1515
         Left            =   180
         TabIndex        =   329
         Top             =   600
         Width           =   5070
         _ExtentX        =   8943
         _ExtentY        =   2672
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS126.frx":2E30
         FormatStyle(2)  =   "frmEMSS126.frx":2F8C
         FormatStyle(3)  =   "frmEMSS126.frx":303C
         FormatStyle(4)  =   "frmEMSS126.frx":30F0
         FormatStyle(5)  =   "frmEMSS126.frx":31C8
         FormatStyle(6)  =   "frmEMSS126.frx":3280
         FormatStyle(7)  =   "frmEMSS126.frx":3360
         ImageCount      =   0
         PrinterProperties=   "frmEMSS126.frx":3380
      End
      Begin EMS.SmartTextBox txtOrg_Desc111 
         Height          =   315
         Index           =   1
         Left            =   2385
         TabIndex        =   335
         TabStop         =   0   'False
         Top             =   2550
         Width           =   2805
         _extentx        =   4948
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":3558
         textfont        =   "frmEMSS126.frx":3584
      End
      Begin EMS.SmartTextBox txtOrg_Desc111 
         Height          =   315
         Index           =   0
         Left            =   2385
         TabIndex        =   336
         TabStop         =   0   'False
         Top             =   2190
         Width           =   2805
         _extentx        =   4948
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":35B0
         textfont        =   "frmEMSS126.frx":35DC
      End
      Begin MSMask.MaskEdBox mskOrgid111 
         Height          =   300
         Index           =   0
         Left            =   1305
         TabIndex        =   337
         Top             =   2190
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid111 
         Height          =   300
         Index           =   1
         Left            =   1305
         TabIndex        =   338
         Top             =   2550
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   1
         Left            =   1035
         TabIndex        =   332
         Top             =   2580
         Width           =   180
      End
      Begin VB.Label lblOrgid111 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Left            =   150
         TabIndex        =   339
         Top             =   2205
         Width           =   1095
      End
      Begin VB.Label Label7 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสทะเบียน"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   420
         TabIndex        =   94
         Top             =   270
         Width           =   975
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "อายุการใช้งาน"
      Height          =   1575
      Index           =   28
      Left            =   480
      TabIndex        =   283
      Top             =   8640
      Width           =   5505
      Begin VB.OptionButton optYear 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ไม่ระบุ"
         ForeColor       =   &H80000006&
         Height          =   315
         Index           =   0
         Left            =   1080
         TabIndex        =   286
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optYear 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ไม่เกิน "
         ForeColor       =   &H80000006&
         Height          =   315
         Index           =   1
         Left            =   1080
         TabIndex        =   285
         Top             =   600
         Width           =   855
      End
      Begin VB.OptionButton optYear 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เกิน "
         ForeColor       =   &H80000006&
         Height          =   315
         Index           =   2
         Left            =   1080
         TabIndex        =   284
         Top             =   915
         Width           =   795
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Index           =   2
         Left            =   2040
         TabIndex        =   287
         TabStop         =   0   'False
         Top             =   960
         Width           =   615
         _extentx        =   1085
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         inputstyle      =   1
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":3608
         textfont        =   "frmEMSS126.frx":3634
         alignment       =   1
         alignment       =   1
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Index           =   1
         Left            =   2040
         TabIndex        =   288
         TabStop         =   0   'False
         Top             =   570
         Width           =   615
         _extentx        =   1085
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         inputstyle      =   1
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":3660
         textfont        =   "frmEMSS126.frx":368C
         alignment       =   1
         alignment       =   1
      End
      Begin VB.Label Label52 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปี"
         Height          =   255
         Left            =   2760
         TabIndex        =   290
         Top             =   600
         Width           =   195
      End
      Begin VB.Label Label51 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปี"
         Height          =   255
         Left            =   2760
         TabIndex        =   289
         Top             =   960
         Width           =   195
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Height          =   1815
      Index           =   25
      Left            =   6360
      TabIndex        =   243
      Top             =   8880
      Visible         =   0   'False
      Width           =   5505
      Begin VB.ComboBox cboMonth132_end 
         Height          =   315
         Left            =   3180
         TabIndex        =   10
         Top             =   600
         Width           =   1395
      End
      Begin VB.ComboBox cboMonth132_start 
         Height          =   315
         Left            =   1530
         TabIndex        =   9
         Top             =   600
         Width           =   1395
      End
      Begin VB.CommandButton cmdOrg_ID132 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2250
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   960
         Width           =   345
      End
      Begin VB.CommandButton cmdOrg_ID132 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2280
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1320
         Width           =   345
      End
      Begin EMS.SmartTextBox txtOrg_Desc132 
         Height          =   315
         Index           =   1
         Left            =   2640
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   1320
         Width           =   2355
         _extentx        =   4154
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":36B8
         textfont        =   "frmEMSS126.frx":36E4
      End
      Begin EMS.SmartTextBox txtOrg_Desc132 
         Height          =   315
         Index           =   0
         Left            =   2640
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   960
         Width           =   2355
         _extentx        =   4154
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":3710
         textfont        =   "frmEMSS126.frx":373C
      End
      Begin EMS.SmartTextBox txtBudgetYear132 
         Height          =   315
         Left            =   1560
         TabIndex        =   8
         Top             =   240
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   2642
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":3768
         textfont        =   "frmEMSS126.frx":3794
      End
      Begin MSMask.MaskEdBox mskOrgCode132 
         Height          =   300
         Index           =   0
         Left            =   1530
         TabIndex        =   11
         Top             =   960
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgCode132 
         Height          =   300
         Index           =   1
         Left            =   1530
         TabIndex        =   14
         Top             =   1320
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label32 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   2
         Left            =   2940
         TabIndex        =   248
         Top             =   630
         Width           =   315
      End
      Begin VB.Label Label70 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   360
         TabIndex        =   247
         Top             =   630
         Width           =   1095
      End
      Begin VB.Label Label71 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   600
         TabIndex        =   246
         Top             =   270
         Width           =   855
      End
      Begin VB.Label lblOrg_ID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Index           =   5
         Left            =   360
         TabIndex        =   245
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label67 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   2
         Left            =   1260
         TabIndex        =   244
         Top             =   1350
         Width           =   180
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3225
      Index           =   26
      Left            =   7200
      TabIndex        =   249
      Top             =   8760
      Width           =   5505
      Begin VB.CommandButton cmdOrg_ID133 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   1965
         TabIndex        =   254
         Top             =   2790
         Width           =   345
      End
      Begin VB.CommandButton cmdOrg_ID133 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   1965
         TabIndex        =   253
         TabStop         =   0   'False
         Top             =   2415
         Width           =   345
      End
      Begin VB.CheckBox chkAll133 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ทั้งหมด"
         Height          =   195
         Left            =   1260
         TabIndex        =   250
         Top             =   495
         Width           =   1185
      End
      Begin EMS.SmartTextBox txtOrg_Desc133 
         Height          =   315
         Index           =   1
         Left            =   2355
         TabIndex        =   251
         TabStop         =   0   'False
         Top             =   2790
         Width           =   2895
         _extentx        =   5106
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":37C0
         textfont        =   "frmEMSS126.frx":37EC
      End
      Begin EMS.SmartTextBox txtOrg_Desc133 
         Height          =   315
         Index           =   0
         Left            =   2355
         TabIndex        =   252
         TabStop         =   0   'False
         Top             =   2415
         Width           =   2895
         _extentx        =   5106
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":3818
         textfont        =   "frmEMSS126.frx":3844
      End
      Begin EMS.SmartTextBox txtrecordDesc 
         Height          =   315
         Index           =   2
         Left            =   360
         TabIndex        =   255
         TabStop         =   0   'False
         Top             =   3780
         Visible         =   0   'False
         Width           =   3315
         _extentx        =   5847
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":3870
         textfont        =   "frmEMSS126.frx":389C
      End
      Begin MSMask.MaskEdBox mskOrgid133 
         Height          =   300
         Index           =   1
         Left            =   1245
         TabIndex        =   256
         Top             =   2790
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid133 
         Height          =   300
         Index           =   0
         Left            =   1245
         TabIndex        =   257
         Top             =   2415
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin GridEX20.GridEX grdData133 
         Height          =   1515
         Left            =   225
         TabIndex        =   258
         Top             =   765
         Width           =   5070
         _ExtentX        =   8943
         _ExtentY        =   2672
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS126.frx":38C8
         FormatStyle(2)  =   "frmEMSS126.frx":3A24
         FormatStyle(3)  =   "frmEMSS126.frx":3AD4
         FormatStyle(4)  =   "frmEMSS126.frx":3B88
         FormatStyle(5)  =   "frmEMSS126.frx":3C60
         FormatStyle(6)  =   "frmEMSS126.frx":3D18
         FormatStyle(7)  =   "frmEMSS126.frx":3DF8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS126.frx":3E18
      End
      Begin VB.Label lblRegType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสทะเบียน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   285
         TabIndex        =   261
         Top             =   495
         Width           =   870
      End
      Begin VB.Label Label67 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   1
         Left            =   840
         TabIndex        =   260
         Top             =   2790
         Width           =   315
      End
      Begin VB.Label lblOrgid133 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         Height          =   195
         Left            =   120
         TabIndex        =   259
         Top             =   2415
         Width           =   1035
      End
   End
   Begin VB.CommandButton cmdPrint 
      BackColor       =   &H00FFFFFF&
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5670
      TabIndex        =   91
      Top             =   6660
      Width           =   1450
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Index           =   10
      Left            =   6960
      TabIndex        =   73
      Top             =   8280
      Width           =   5505
      Begin VB.ComboBox cboMonth102 
         Height          =   315
         Left            =   3015
         TabIndex        =   26
         Top             =   330
         Width           =   1395
      End
      Begin EMS.SmartTextBox txtBudgetYr 
         Height          =   315
         Index           =   3
         Left            =   1830
         TabIndex        =   25
         Top             =   330
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   0
         maxvalue        =   2642
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":3FF0
         textfont        =   "frmEMSS126.frx":401C
      End
      Begin EMS.SmartTextBox txtEN_idfrom 
         Height          =   315
         Index           =   0
         Left            =   1830
         TabIndex        =   27
         Top             =   720
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":4048
         textfont        =   "frmEMSS126.frx":4074
      End
      Begin EMS.SmartTextBox txtEN_idto 
         Height          =   315
         Index           =   0
         Left            =   3030
         TabIndex        =   28
         Top             =   735
         Width           =   675
         _extentx        =   1191
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":40A0
         textfont        =   "frmEMSS126.frx":40CC
      End
      Begin VB.Label Label50 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2550
         TabIndex        =   266
         Top             =   360
         Width           =   390
      End
      Begin VB.Label Label21 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   870
         TabIndex        =   109
         Top             =   360
         Width           =   855
      End
      Begin VB.Label lblEN_id 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   510
         TabIndex        =   97
         Top             =   750
         Width           =   1245
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2535
         TabIndex        =   96
         Top             =   750
         Width           =   315
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Index           =   18
      Left            =   6720
      TabIndex        =   161
      Top             =   8760
      Width           =   5505
      Begin VB.OptionButton OptType125 
         BackColor       =   &H00C0FFFF&
         Caption         =   "สภาพดัชนี"
         Height          =   345
         Index           =   0
         Left            =   1440
         TabIndex        =   163
         Top             =   495
         Value           =   -1  'True
         Width           =   1155
      End
      Begin VB.OptionButton OptType125 
         BackColor       =   &H00C0FFFF&
         Caption         =   "สถานะเครื่องจักร"
         Height          =   345
         Index           =   1
         Left            =   2730
         TabIndex        =   162
         Top             =   495
         Width           =   1515
      End
      Begin EMS.SmartTextBox txtBudgetYr125 
         Height          =   315
         Left            =   1485
         TabIndex        =   165
         Top             =   990
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":40F8
         textfont        =   "frmEMSS126.frx":4124
      End
      Begin VB.Label Label41 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   395
         TabIndex        =   166
         Top             =   1020
         Width           =   915
      End
      Begin VB.Label Label40 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทข้อมูล"
         Height          =   225
         Left            =   315
         TabIndex        =   164
         Top             =   540
         Width           =   945
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1245
      Index           =   0
      Left            =   7680
      TabIndex        =   64
      Top             =   7680
      Width           =   5505
      Begin EMS.SmartTextBox txtEN_idfrom 
         Height          =   315
         Index           =   2
         Left            =   1860
         TabIndex        =   37
         Top             =   540
         Width           =   735
         _extentx        =   1296
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":4150
         textfont        =   "frmEMSS126.frx":417C
      End
      Begin EMS.SmartTextBox txtEN_idto 
         Height          =   315
         Index           =   2
         Left            =   2940
         TabIndex        =   38
         Top             =   540
         Width           =   705
         _extentx        =   1244
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":41A8
         textfont        =   "frmEMSS126.frx":41D4
      End
      Begin VB.Label Label15 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2640
         TabIndex        =   85
         Top             =   540
         Width           =   315
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   480
         TabIndex        =   84
         Top             =   540
         Width           =   1215
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Index           =   3
      Left            =   6180
      TabIndex        =   67
      Top             =   10170
      Width           =   5505
      Begin VB.ComboBox cboSort 
         Height          =   315
         Left            =   1500
         Style           =   2  'Dropdown List
         TabIndex        =   36
         Top             =   420
         Width           =   2715
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เรียง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   900
         TabIndex        =   86
         Top             =   420
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6700
      Left            =   0
      TabIndex        =   74
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1575
         Index           =   2
         Left            =   5760
         TabIndex        =   66
         Top             =   2760
         Width           =   5445
         Begin VB.CommandButton cmdOrg_ID117 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   1920
            TabIndex        =   263
            TabStop         =   0   'False
            Top             =   1080
            Width           =   375
         End
         Begin VB.ComboBox cboMonth117 
            Height          =   315
            Left            =   2430
            TabIndex        =   19
            Top             =   300
            Width           =   1395
         End
         Begin VB.CommandButton cmdOrg_ID117 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   1920
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   690
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBudgetYr1 
            Height          =   315
            Left            =   1245
            TabIndex        =   18
            Top             =   300
            Width           =   660
            _extentx        =   1164
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            inputstyle      =   1
            maxlength       =   4
            maxvalue        =   2642
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":4200
            textfont        =   "frmEMSS126.frx":422C
         End
         Begin MSMask.MaskEdBox mskOrgCode117 
            Height          =   300
            Index           =   0
            Left            =   1260
            TabIndex        =   20
            Top             =   690
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrg_Desc117 
            Height          =   315
            Index           =   0
            Left            =   2310
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   690
            Width           =   2925
            _extentx        =   5159
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":4258
            textfont        =   "frmEMSS126.frx":4284
         End
         Begin EMS.SmartTextBox txtOrg_Desc117 
            Height          =   315
            Index           =   1
            Left            =   2310
            TabIndex        =   264
            TabStop         =   0   'False
            Top             =   1080
            Width           =   2925
            _extentx        =   5159
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":42B0
            textfont        =   "frmEMSS126.frx":42DC
         End
         Begin MSMask.MaskEdBox mskOrgCode117 
            Height          =   300
            Index           =   1
            Left            =   1260
            TabIndex        =   21
            Top             =   1080
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label67 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   1020
            TabIndex        =   265
            Top             =   1110
            Width           =   180
         End
         Begin VB.Label Label49 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "เดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1965
            TabIndex        =   262
            Top             =   330
            Width           =   390
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์ฯต้นสังกัด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   165
            TabIndex        =   78
            Top             =   720
            Width           =   1035
         End
         Begin VB.Label lblYear1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   330
            TabIndex        =   77
            Top             =   330
            Width           =   870
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFFF&
         Height          =   975
         Index           =   14
         Left            =   5760
         TabIndex        =   117
         Top             =   4440
         Visible         =   0   'False
         Width           =   5445
         Begin VB.CommandButton cmdCon_no 
            Caption         =   "...."
            Height          =   315
            Left            =   4110
            TabIndex        =   118
            TabStop         =   0   'False
            Top             =   390
            Width           =   345
         End
         Begin EMS.SmartTextBox txtCon_no 
            Height          =   315
            Left            =   1650
            TabIndex        =   32
            Top             =   390
            Width           =   2385
            _extentx        =   4207
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   40
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":4308
            textfont        =   "frmEMSS126.frx":4334
         End
         Begin VB.Label lblcon_no 
            BackStyle       =   0  'Transparent
            Caption         =   "สัญญาเลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   285
            Left            =   720
            TabIndex        =   119
            Top             =   450
            Width           =   855
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Index           =   31
         Left            =   5760
         TabIndex        =   320
         Top             =   3840
         Width           =   5445
         Begin EMS.SmartTextBox txtEqTypeCode31_From 
            Height          =   315
            Left            =   1920
            TabIndex        =   321
            Top             =   510
            Width           =   675
            _extentx        =   1191
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            maxlength       =   2
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":4360
            textfont        =   "frmEMSS126.frx":438C
         End
         Begin EMS.SmartTextBox txtEqTypeCode31_To 
            Height          =   315
            Left            =   2970
            TabIndex        =   322
            Top             =   510
            Width           =   675
            _extentx        =   1191
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   2
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":43B8
            textfont        =   "frmEMSS126.frx":43E4
         End
         Begin VB.Label Label57 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   2760
            TabIndex        =   324
            Top             =   540
            Width           =   315
         End
         Begin VB.Label Label56 
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            Height          =   195
            Left            =   690
            TabIndex        =   323
            Top             =   570
            Width           =   1215
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Index           =   1
         Left            =   5850
         TabIndex        =   65
         Top             =   5280
         Width           =   5445
         Begin EMS.SmartTextBox txtBudgetYr 
            Height          =   315
            Index           =   0
            Left            =   2820
            TabIndex        =   17
            Top             =   450
            Width           =   855
            _extentx        =   1508
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            inputstyle      =   1
            maxlength       =   4
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":4410
            textfont        =   "frmEMSS126.frx":443C
         End
         Begin VB.Label lblyear 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1770
            TabIndex        =   76
            Top             =   480
            Width           =   855
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFFF&
         Caption         =   "อายุการใช้งาน"
         Height          =   1575
         Index           =   6
         Left            =   5880
         TabIndex        =   70
         Top             =   2640
         Width           =   5445
         Begin VB.OptionButton optUsage11 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เกิน "
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   2
            Left            =   1080
            TabIndex        =   52
            Top             =   915
            Width           =   795
         End
         Begin VB.OptionButton optUsage11 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ไม่เกิน "
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   1
            Left            =   1080
            TabIndex        =   50
            Top             =   600
            Width           =   855
         End
         Begin VB.OptionButton optUsage11 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ไม่ระบุ"
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   0
            Left            =   1080
            TabIndex        =   49
            Top             =   300
            Value           =   -1  'True
            Width           =   855
         End
         Begin EMS.SmartTextBox txtUsage11 
            Height          =   315
            Index           =   2
            Left            =   2040
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   960
            Width           =   615
            _extentx        =   1085
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            inputstyle      =   1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":4468
            textfont        =   "frmEMSS126.frx":4494
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtUsage11 
            Height          =   315
            Index           =   1
            Left            =   2040
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   585
            Width           =   615
            _extentx        =   1085
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            inputstyle      =   1
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":44C0
            textfont        =   "frmEMSS126.frx":44EC
            alignment       =   1
            alignment       =   1
         End
         Begin VB.Label Label13 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ปี"
            Height          =   255
            Left            =   2760
            TabIndex        =   80
            Top             =   960
            Width           =   195
         End
         Begin VB.Label Label12 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ปี"
            Height          =   255
            Left            =   2760
            TabIndex        =   79
            Top             =   600
            Width           =   195
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFFF&
         Caption         =   "EMSR116"
         Height          =   1455
         Index           =   13
         Left            =   5820
         TabIndex        =   112
         Top             =   1140
         Visible         =   0   'False
         Width           =   5445
         Begin EMS.SmartTextBox txtOrg_Desc 
            Height          =   315
            Index           =   3
            Left            =   2220
            TabIndex        =   115
            TabStop         =   0   'False
            Top             =   780
            Width           =   2985
            _extentx        =   5265
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS126.frx":4518
            textfont        =   "frmEMSS126.frx":4544
         End
         Begin VB.CommandButton cmdOrg_ID 
            Caption         =   "..."
            Height          =   300
            Index           =   3
            Left            =   1830
            TabIndex        =   114
            TabStop         =   0   'False
            Top             =   780
            Width           =   345
         End
         Begin VB.ComboBox cboTax_Date 
            Height          =   315
            Index           =   0
            Left            =   1110
            Style           =   2  'Dropdown List
            TabIndex        =   34
            Top             =   390
            Width           =   1935
         End
         Begin MSMask.MaskEdBox mskOrgid 
            Height          =   300
            Index           =   3
            Left            =   1110
            TabIndex        =   35
            Top             =   780
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblOrg_ID 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "ศูนย์ฯต้นสังกัด"
            Height          =   195
            Index           =   2
            Left            =   30
            TabIndex        =   116
            Top             =   810
            Width           =   1035
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            Caption         =   "งวดภาษี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   113
            Top             =   420
            Width           =   570
         End
      End
      Begin VB.Frame fraReport 
         BackColor       =   &H00C0FFFF&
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
         Index           =   7
         Left            =   5760
         TabIndex        =   71
         Top             =   3840
         Width           =   5445
         Begin VB.CommandButton cmdNumber_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3990
            Style           =   1  'Graphical
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   420
            Width           =   345
         End
         Begin MSMask.MaskEdBox mskDoh_id 
            Height          =   300
            Left            =   2130
            TabIndex        =   33
            Top             =   420
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            PromptInclude   =   0   'False
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.Label Label14 
            BackColor       =   &H00C0FFFF&
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   83
            Top             =   450
            Width           =   1575
         End
      End
      Begin VB.Frame franame 
         BackColor       =   &H00FFFFFF&
         Height          =   735
         Left            =   5640
         TabIndex        =   81
         Top             =   120
         Width           =   5955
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
            Left            =   30
            TabIndex        =   82
            Top             =   150
            Width           =   5595
         End
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เงื่อนไขการออกรายงาน"
         Height          =   5625
         Left            =   5640
         TabIndex        =   63
         Top             =   870
         Width           =   5955
      End
      Begin MSComctlLib.TreeView treeReport 
         Height          =   6375
         Left            =   120
         TabIndex        =   75
         Top             =   210
         Width           =   5415
         _ExtentX        =   9551
         _ExtentY        =   11245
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
   Begin VB.CommandButton cmdEnd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   375
      Left            =   10260
      TabIndex        =   93
      Top             =   6660
      Width           =   1450
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตัวอย่างก่อนพิมพ์"
      Height          =   375
      Left            =   8730
      TabIndex        =   92
      Top             =   6660
      Width           =   1450
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   5640
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   0
      TabIndex        =   101
      Top             =   6530
      Width           =   5475
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   345
         Left            =   5040
         TabIndex        =   90
         TabStop         =   0   'False
         Top             =   150
         Width           =   345
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1050
         TabIndex        =   89
         Top             =   180
         Width           =   3945
         _extentx        =   6959
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disablebackcolor=   16777215
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS126.frx":4570
         textfont        =   "frmEMSS126.frx":459C
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลงFile :"
         Height          =   285
         Left            =   60
         TabIndex        =   88
         Top             =   180
         Width           =   1035
      End
   End
End
Attribute VB_Name = "frmEMSS126"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS126"
Private Const SCREEN_ID = "EMSS126"
Private Const TITLE_NAME = "รายงานเครื่องจักรกล"

Private rpt As clsReport
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private Const R131_STATUS_0_DESC = ""
Private Const R131_STATUS_1_DESC = "มีอยู่"
Private Const R131_STATUS_2_DESC = "จำหน่ายแล้ว"
Private Const R131_STATUS_0 = ""
Private Const R131_STATUS_1 = "1"
Private Const R131_STATUS_2 = "2"

Private Const WORK_FUND_DESC = "งานเงินทุนหมุนเวียน"
Private Const WORK_BUDGET_DESC = "งานนอกเงินทุนหมุนเวียน"
Private Const WORK_ALL_DESC = "ทั้งหมด"

Private mErrCode As Long
Private mstrBuget_type As String
Private StrService_Opt As String
Dim FlagLoad_Record As Boolean

Private mORGFrom As String
Private mORGTo As String
Private mORGID132(0 To 1) As String
Private mORGID117(0 To 1) As String
Private mORGID140(0 To 1) As String
Private mOrgId As String
Private mOrgcodeF123 As String
Private mOrgcodeF104_fr As String
Private mOrgcodeF104_to As String
Private mOrgcodeF111_fr As String
Private mOrgcodeF111_to As String
Private mOrgcodeF136_Receipt_From As String
Private mOrgcodeF136_Receipt_To As String
Private mrecord_code() As String
Private mCurent_key_Report As String
Private mrecord_id As String
Private mOrgtask() As String

Private Type TypeRecord
    reg_type_id As String
    REG_TYPE_CODE As String
    REG_TYPE_NAME As String
End Type
Private mArRecord() As TypeRecord
Private Const mConstMachineFormat13 = "__-_____-____-__"
Private mDoh_ID As String
Private Const CONST_REPORT_101 = 0
Private Const CONST_REPORT_102 = 1
Private Const CONST_REPORT_103 = 2
Private Const CONST_REPORT_104 = 3
Private Const CONST_REPORT_105 = 4
Private Const CONST_REPORT_106 = 5
Private Const CONST_REPORT_107 = 6

Dim FlagSelectRpt As Boolean
Dim mSCREEN_id As String
Dim mCon_id As String

Private mCArray_Lock As CgrdArray
Private Const CONST_COL_COUNT_LOCK = 2
Private Enum COL_LOCK
   Lock_Reason_Code = 0
   Lock_Reason_Name
End Enum

Private Enum COL_STOP_USE
   All = 0
   Stop_Use = 1
   No_Stop_Use = 2
End Enum

Private mCGridEX_108 As CGridEX
Private mCArray_108 As CgrdArray
Private mCGridEX_109 As CGridEX
Private mCArray_109 As CgrdArray
Private mCGridEX_111 As CGridEX
Private mCArray_111 As CgrdArray
Private mCGridEX_RegisterType As CGridEX
Private mCArray_RegisterType As CgrdArray
Private Const CONST_COL_COUNT_REGISTER_TYPE = 4
Private Enum COL_REGISTER_TYPE
   REG_TYPE_CODE = 1
   REG_TYPE_NAME
   reg_type_id
End Enum

Private Sub cboStopUse_Click()
On Error GoTo ErrHandle
   
   'ยังไม่แจ้งหยุดใช้
   If cboStopUse.listindex = No_Stop_Use Then
      mskDate(6).enabled = False
      mskDate(7).enabled = False
      cmdDate(6).enabled = False
      cmdDate(7).enabled = False
   Else
      mskDate(6).enabled = True
      mskDate(7).enabled = True
      cmdDate(6).enabled = True
      cmdDate(7).enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStopUse_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chk108_Click()
On Error GoTo ErrHandle
   
   Dim i As Long
   If chk108.value = checked Then
      For i = 0 To grdData108.Rowcount
         mCArray_RegisterType(i, 0) = checked
      Next i
   Else
      For i = 0 To grdData108.Rowcount
         mCArray_RegisterType(i, 0) = Unchecked
      Next i
   End If
   
   mCGridEX_RegisterType.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chk108_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chk109_Click()
On Error GoTo ErrHandle

   Dim i As Long
   If chk109.value = checked Then
      For i = 0 To grdData109.Rowcount
         mCArray_RegisterType(i, 0) = checked
      Next i
   Else
      For i = 0 To grdData109.Rowcount
         mCArray_RegisterType(i, 0) = Unchecked
      Next i
   End If
   
   mCGridEX_RegisterType.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chk109_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chk111_Click()
On Error GoTo ErrHandle
   
   Dim i As Long
   
   If chk111.value = checked Then
      For i = 0 To grdData111.Rowcount
         mCArray_RegisterType(i, 0) = checked
      Next i
   Else
      For i = 0 To grdData111.Rowcount
         mCArray_RegisterType(i, 0) = Unchecked
      Next i
   End If
   
   mCGridEX_RegisterType.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chk111_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chk140_Click()
On Error GoTo ErrHandle

   Dim i As Long
   If chk140.value = checked Then
      For i = 0 To grdData140.Rowcount
         mCArray_RegisterType(i, 0) = checked
      Next i
   Else
      For i = 0 To grdData140.Rowcount
         mCArray_RegisterType(i, 0) = Unchecked
      Next i
   End If
   
   mCGridEX_RegisterType.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chk140_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkInsurCls_Click()
On Error GoTo ErrHandle
   If chkInsurCls.value = checked Then
      cboClsInsurType.enabled = True
      cboClsInsurType.Locked = False
      cboClsInsurType.listindex = -1
   Else
      cboClsInsurType.enabled = False
      cboClsInsurType.Locked = True
      cboClsInsurType.Text = ""
      cboClsInsurType.listindex = -1
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkInsurCls_Click")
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
   
   Dim isCheked As Boolean
   
   isCheked = CBool(chkToFile.value)
   
   cmdToFile.enabled = isCheked
   txtToFile.Locked = Not isCheked
   txtToFile.Text = IIf(isCheked, gAppPathReport & mCurent_key_Report & ".csv", "") 'treeReport.SelectedItem.Key & ".txt"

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

Private Sub MyCmdCon_noClick()
On Error GoTo ErrHandle
Dim frm As frmEMSS127
   
   Set frm = New frmEMSS127
   Load frm

   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtCon_no.Text = frm.gCONNO
   End If
   Unload frm
   mLock.UnlockUI
   If txtCon_no.enabled Then txtCon_no.SetFocus
   Set frm = Nothing
   mLock.LockUI
   
' Debug.Print "cmdCon_no_Click#2", treeReport.SelectedItem.Text
'   Debug.Print "me.Enabled =", Me.Enabled
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdCon_noClick")
   Err.Raise gErrhandler.LastErrNo, "MyCmdCon_noClick", gErrhandler.LastErrMsg
End Sub


Private Sub cmdDOH135_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MyDoh_idClick(mskDOH135, mDoh_ID)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDOH135_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   FlagLoad_Record = False
   Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdNumber_id_Click()
On Error GoTo ErrHandle
Dim a As String
   If Not mLock.LockUI Then
      Exit Sub
   End If


   
   Call MyDoh_idClick(mskDoh_id, mDoh_ID)

   
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNumber_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyDoh_idClick(ByRef txt As control, ByRef txtdohid As String)
On Error GoTo ErrHandle
Dim frm As frmEMSS128
Dim sFormat As String
Dim intLenght As Long
Dim sDoh_No As String
Dim aa As String
   Set frm = New frmEMSS128
   intLenght = 8
   Screen.MousePointer = vbHourglass
   
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      aa = Replace$(frm.DOH_NO, "-", "")
      txt.Text = Format_Machine(aa)
      txtdohid = frm.DOH_ID
   End If

   mLock.UnlockUI
'   If mskDoh_id.enabled Then mskDoh_id.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDoh_idClick")
   Err.Raise gErrhandler.LastErrNo, "MyDoh_idClick", gErrhandler.LastErrMsg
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
   Set frm = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
End Sub


Private Sub cmdOrg_id_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid(Index), txtOrg_Desc(Index))
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID104_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid104(Index), txtOrg_Desc104(Index))
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID104_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID117_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call MycmdOrg_idClick(mskOrgCode117(Index), txtOrg_Desc117(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID117_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID123_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call MycmdOrg_idClick(mskOrgid123, txtDescOrg123)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID126_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdOrg_ID124_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call MycmdOrg_idClick(mskOrgid124(Index), txtDescOrg124(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID124_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID126_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call MycmdOrg_idClick(mskOrgid126(Index), txtDescOrg126(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID126_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID129_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid129(Index), txtDescOrg129(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID129_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID130_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call MycmdOrg_idClick(mskOrgid130(Index), txtOrg_Desc130(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID130_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadDataEcoLife() As Boolean
On Error GoTo ErrHandle

   cboEcoLife105.AddItem "ทั้งหมด"
   cboEcoLife105.AddItem "อยู่ในอายุ"
   cboEcoLife105.AddItem "เกิน 1 เท่า แต่ไม่ถึง 1.5 เท่า"
   cboEcoLife105.AddItem "ตั้งแต่ 1.5 เท่าขึ้นไป"
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEcoLife")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataStatus() As Boolean
On Error GoTo ErrHandle

'   cboStatus.AddItem "ที่มีอยู่"
'   cboStatus.AddItem "จำหน่ายแล้ว"

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataStatus")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataStopUse() As Boolean
On Error GoTo ErrHandle

   cboStopUse.AddItem "ทั้งหมด"
   cboStopUse.AddItem "แจ้งหยุดใช้แล้ว"
   cboStopUse.AddItem "ยังไม่แจ้งหยุดใช้"
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataStopUse")
   Err.Raise gErrhandler.LastErrNo, "LoadDataStopUse", gErrhandler.LastErrMsg
End Function

Private Function LoadDataReason() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_LOCK) As String
   Dim i As Long
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_LockReasonCode As String
   Dim out_LockReasonName As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_LockReasonCode As Long
   Dim lng_LockReasonName As Long
   Dim blnEOF As Boolean
   
   LoadDataReason = False

   Call mCArray_Lock.init(CONST_COL_COUNT_LOCK)
   mCArray_Lock.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstLockReason", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   out_LockReasonCode = SASDGetValue(gSaSc, rcode, "LOCK_REASON_CODE")
   out_LockReasonName = SASDGetValue(gSaSc, rcode, "LOCK_REASON_NAME")
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   lng_LockReasonCode = 1
   lng_LockReasonName = 1
   cboLock.AddItem ("")
   For i = 0 To Rowcount - 1
      pData(COL_LOCK.Lock_Reason_Code) = Trim$(GetParam(out_LockReasonCode, lng_LockReasonCode, blnEOF))
      pData(COL_LOCK.Lock_Reason_Name) = Trim$(GetParam(out_LockReasonName, lng_LockReasonName, blnEOF))
   
      mCArray_Lock.Add pData
      Call cboLock.AddItem(pData(COL_LOCK.Lock_Reason_Name))
   Next i

   LoadDataReason = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataReason")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRegisterType() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_REGISTER_TYPE) As String
   Dim i As Long
   
   LoadDataRegisterType = False

   mCArray_RegisterType.Clear
   mCGridEX_RegisterType.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstRegisterType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROWS"))
   
   For i = 0 To Rowcount - 1
      pData(0) = "0"
      pData(1) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_CODE", i)
      pData(2) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_NAME", i)
      pData(3) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_ID", i)
     
      mCArray_RegisterType.Add pData
   Next i

   mCGridEX_RegisterType.Rebind
   LoadDataRegisterType = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRegisterType")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdOrg_ID111_Click(Index As Integer)
On Error GoTo ErrHandle

   Call MycmdOrg_idClick(mskOrgid111(Index), txtOrg_Desc111(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID111_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID131_Click(Index As Integer)
On Error GoTo ErrHandle

   Call MycmdOrg_idClick(mskOrgid131(Index), txtOrg_Desc131(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID131_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID132_Click(Index As Integer)
On Error GoTo ErrHandle

   Call MycmdOrg_idClick(mskOrgCode132(Index), txtOrg_Desc132(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID132_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID133_Click(Index As Integer)
On Error GoTo ErrHandle

   Call MycmdOrg_idClick(mskOrgid133(Index), txtOrg_Desc133(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID133_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID134_Click(Index As Integer)
On Error GoTo ErrHandle

   Call MycmdOrg_idClick(mskOrgid134(Index), txtOrg_Desc134(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID134_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID136_Click(Index As Integer)
On Error GoTo ErrHandle

   Call MycmdOrg_idClick(mskOrgid136(Index), txtOrg_Desc136(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID136_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_ID140_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call MycmdOrg_idClick(mskOrgCode140(Index), txtOrg_Desc140(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_ID140_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPreview_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   'Debug.Print "cmdPreview_Click", treeReport.SelectedItem.Text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
'#############  validate report  ################
   If Not Validate_date_Preview Then
      GoTo BEFORE_EXIT
   End If
   If chkToFile.value And txtToFile.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " Part File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
'#############  Load Form Preview ################
   
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
'#############  save file ################
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
'#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
'############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPreview_Click")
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

   If cmdPrint.value = False Then Exit Sub
   cmdPrint.value = False
   
   
      'Debug.Print "cmdPreview_Click", treeReport.SelectedItem.Text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
'#############  validate report  ################
   If Not Validate_date_Preview Then
      GoTo BEFORE_EXIT
   End If
   If chkToFile.value And txtToFile.Text = "" Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      Call GetResMsg(0, GetMsg(Missing_Data, " Part File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
'#############  Load Form Preview ################
   
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
'#############  save file ################
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
'#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
   
   
   Set frmPrintDialog.vsPrinterObject = frmPreview.mSVSP.VSPrinterObj
   mLock.UnlockUI
   frmPrintDialog.Show vbModal
   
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

   Dim i As Long
   Dim j As Long
   Dim k As Integer
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCArray_Lock = New CgrdArray
   Call InitForm_Style(Me, True, True)
   
   mSCREEN_id = SCREEN_ID & "-" & gCurrBudgetEquipType
   Call SetHideFra
   
   For j = 0 To cboMonth.count - 1
      cboMonth(j).AddItem ""
      If j <> 1 Or j <> 2 Then GoTo NEXT_LOOP
      For i = 1 To 12
         cboMonth(j).AddItem LongMonthTH(i)
      Next i
NEXT_LOOP:
   Next j
   
   '//***  แยกเงื่อนไขของ Report
   Select Case Trim(frmMain.lblBudEquipType.Caption)
      Case "งานเงินทุนหมุนเวียน" 'งานเงินทุน
         
         Call LoadReportIn_Buget
         Call SetTreePermission(mSCREEN_id, treeReport, gCurrBudgetEquipType)
      Case "นอกเงินทุนหมุนเวียน" 'นอกเงินทุน
         Call LoadReportOut_Buget
         Call SetTreePermission(mSCREEN_id, treeReport, gCurrBudgetEquipType)
      Case Else 'ส่วนวิชาการ
         mSCREEN_id = SCREEN_ID & "-C"
         Call LoadReport
         Call SetTreePermission(mSCREEN_id, treeReport, "")
   End Select
   Call SetUI_Frmload
   
   For k = 0 To cmdDate.count - 1
      cmdDate(k).Picture = LoadResPicture("CALENDAR", 0)
   Next
   FlagSelectRpt = False
   cmdPreview.enabled = False
   cmdPrint.enabled = False
   txtToFile.Locked = True
   Call LoadCbo
'   Call InitGrid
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

Private Sub LoadCbo()
On Error GoTo ErrHandle

   Call LoadCboOrgListTask(cboOrgTask, mOrgtask)
         
   Call LoadComboBudgetMonth(cboMonth(0))
   Call LoadComboMonth(cboMonth(1))
   Call LoadComboMonth(cboMonth(2))
   Call LoadComboBudgetMonth(cboMonth(3))
   Call LoadComboBudgetMonth(cboMonth(4))
   Call LoadComboBudgetMonth(cboMonth(5))
   Call LoadComboBudgetMonth(cboMonth(6))
   Call LoadComboBudgetMonth(cboMonth102)
   Call LoadComboBudgetMonth(cboMonth103)
   Call LoadComboBudgetMonth(cboMonth117)
   Call LoadComboBudgetMonth(cboMonth132_end)
   Call LoadComboBudgetMonth(cboMonth132_start)
   Call init_cboBudgetEquipType(cboBudgetEquipType127)
   Call set_cboBudgetEquipType(cboBudgetEquipType127, gCurrBudgetEquipType)
   Call init_cboBudgetEquipType(cboBudgetEquipType128)
   Call set_cboBudgetEquipType(cboBudgetEquipType128, gCurrBudgetEquipType)
   Call init_cboBudgetEquipType(cboBudgetEquipType129)
   Call set_cboBudgetEquipType(cboBudgetEquipType129, gCurrBudgetEquipType)
   Call init_cboBudgetEquipType(cboBgType)
   Call set_cboBudgetEquipType(cboBgType, gCurrBudgetEquipType)
   Call LoadDataEcoLife
   
   cboStatus.AddItem R131_STATUS_0_DESC
   cboStatus.AddItem R131_STATUS_1_DESC
   cboStatus.AddItem R131_STATUS_2_DESC
   
'   cboBgType.Clear
'   cboBgType.AddItem "งานเงินทุนหมุนเวียน"
'   cboBgType.AddItem "นอกเงินทุนหมุนเวียน"
'   cboBgType.AddItem "ทั้งหมด"
'   cboBgType.listindex = 2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCbo")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
'//** งานนอกเงินทุน
Private Sub LoadReportOut_Buget()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetHideFra
   i = 0
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "EMSS126", "รายงานเครื่องจักรกล"
   With treeReport
   
      '1****
      .Nodes.Add "EMSS126", tvwChild, "EMSR101", (i + 1) & ".รายงานประวัติคุมทรัพย์สิน"
      i = i + 1

      .Nodes.Add "EMSS126", tvwChild, "EMSR135", (i + 1) & ".รายงานทะเบียนคุมทรัพย์สิน"
      i = i + 1

      '4****
      .Nodes.Add "EMSS126", tvwChild, "EMSF104", (i + 1) & ".รายงานผลการตรวจสอบครุภัณฑ์"
      i = i + 1
      
      '5***
      .Nodes.Add "EMSS126", tvwChild, "EMSR105", (i + 1) & ".รายงานสรุปการใช้งานเครื่องจักรกล"
      i = i + 1
      
      '6***
      .Nodes.Add "EMSS126", tvwChild, "EMSR106", (i + 1) & ".รายงานสรุปจำนวนเครื่องจักรกล"
      i = i + 1
      
      '8*** 07/10/2004
      .Nodes.Add "EMSS126", tvwChild, "EMSR123", (i + 1) & ".สรุปผลการตรวจสอบรายงานคงคลังเครื่องจักร/ยานพาหนะ แยกตามประเภทเครื่องจักร"
      i = i + 1
      
      '9*** 07/10/2004
      .Nodes.Add "EMSS126", tvwChild, "EMSR124", (i + 1) & ".สรุปผลการตรวจสอบคงคลังเครื่องจักร/ยานพาหนะ"
      i = i + 1
      
      '10*** 07/10/2004
      .Nodes.Add "EMSS126", tvwChild, "EMSR125", (i + 1) & ".สรุปรายงานคงคลังเครื่องจักร/ยานพาหนะ"
      i = i + 1
      
      '11*** 07/10/2004
      .Nodes.Add "EMSS126", tvwChild, "EMSR126", (i + 1) & ".สรุปผลรายงานคงคลังเครื่องจักร/ยานพาหนะ แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
      i = i + 1
      
      '12*** 09/02/2006
      .Nodes.Add "EMSS126", tvwChild, "EMSR127", (i + 1) & ".รายงานสรุปการใช้งานเครื่องจักรรายเดือน"
      i = i + 1
      
      '13*** 11/02/2006
      .Nodes.Add "EMSS126", tvwChild, "EMSR128", (i + 1) & ".รายงานหมายเลขเครื่องจักรกล เรียงตามกลุ่มเครื่องจักร"
      i = i + 1
      
      '14*** 11/02/2006
      .Nodes.Add "EMSS126", tvwChild, "EMSR129", (i + 1) & ".รายงานหมายเลขเครื่องจักรกล เรียงตามศูนย์เครื่องจักรกลต้นสังกัด"
      i = i + 1
      
      .Nodes.Add "EMSS126", tvwChild, "EMSR130", (i + 1) & ".รายงานการ Lock เครื่องจักรกล"
      i = i + 1
      
      .Nodes.Add "EMSS126", tvwChild, "EMSR136", (i + 1) & ".รายงานทะเบียนหนังสือส่ง - รับงานประกันภัย"
      i = i + 1
      
      .Nodes.Add "EMSS126", tvwChild, "EMSR137", (i + 1) & ".รายงานหมายเลขเครื่องยนต์ไม่ตรงกับที่จดทะเบียนครั้งแรก"
      i = i + 1
      
      treeReport.Nodes(1).Expanded = True
      
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReportOut_Buget")
   Err.Raise gErrhandler.LastErrNo, "LoadReportOut_Buget", gErrhandler.LastErrMsg
End Sub
'//** งานเงินทุน
Private Sub LoadReportIn_Buget()
On Error GoTo ErrHandle
Dim i As Integer
   
   Call SetHideFra
   i = 0
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "EMSS126", "รายงานเครื่องจักรกล"
   With treeReport
      
      '2****
      .Nodes.Add "EMSS126", tvwChild, "EMSR102", (i + 1) & ".รายงานค่าเสื่อม"
      i = i + 1
      
      '*** รายงานค่าเสื่อมแยกตามหน่วยงาน
      .Nodes.Add "EMSS126", tvwChild, "EMSR117", (i + 1) & ".รายงานค่าเสื่อมแยกตามศูนย์เครื่องจักรกลต้นสังกัด"
      i = i + 1
      
      
      '3****
      .Nodes.Add "EMSS126", tvwChild, "EMSR103", (i + 1) & ".รายงานสรุปค่าเสื่อม"
      i = i + 1
      
      '4****
      .Nodes.Add "EMSS126", tvwChild, "EMSR132", (i + 1) & ".รายงานสรุปค่าเสื่อม แยกตามศูนย์เครื่องจักรกล"
      i = i + 1
      
      
      .Nodes.Add "EMSS126", tvwChild, "EMSF104", (i + 1) & ".รายงานผลการตรวจสอบครุภัณฑ์"
      i = i + 1
      
      '5***
      .Nodes.Add "EMSS126", tvwChild, "EMSR105", (i + 1) & ".รายงานสรุปการใช้งานเครื่องจักรกล"
      i = i + 1
      
      '6***
      .Nodes.Add "EMSS126", tvwChild, "EMSR106", (i + 1) & ".รายงานสรุปจำนวนเครื่องจักรกล"
      i = i + 1
      
      '7***
      .Nodes.Add "EMSS126", tvwChild, "EMSR101", (i + 1) & ".รายงานประวัติคุมทรัพย์สิน"
      i = i + 1
      
      .Nodes.Add "EMSS126", tvwChild, "EMSR135", (i + 1) & ".รายงานทะเบียนคุมทรัพย์สิน"
      i = i + 1
      
      '8*** 07/10/2004
      .Nodes.Add "EMSS126", tvwChild, "EMSR123", (i + 1) & ".สรุปผลการตรวจสอบรายงานคงคลังเครื่องจักร/ยานพาหนะ แยกตามประเภทเครื่องจักร"
      i = i + 1
      
      '9*** 07/10/2004
      .Nodes.Add "EMSS126", tvwChild, "EMSR124", (i + 1) & ".สรุปผลการตรวจสอบคงคลังเครื่องจักร/ยานพาหนะ"
      i = i + 1
      
      '10*** 07/10/2004
      .Nodes.Add "EMSS126", tvwChild, "EMSR125", (i + 1) & ".สรุปรายงานคงคลังเครื่องจักร/ยานพาหนะ"
      i = i + 1
      
      '11*** 07/10/2004
      .Nodes.Add "EMSS126", tvwChild, "EMSR126", (i + 1) & ".สรุปผลรายงานคงคลังเครื่องจักร/ยานพาหนะ แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
      i = i + 1
      
      '12***
      .Nodes.Add "EMSS126", tvwChild, "EMSR127", (i + 1) & ".รายงานสรุปการใช้งานเครื่องจักรรายเดือน"
      i = i + 1
      
      '13*** 11/02/2006
      .Nodes.Add "EMSS126", tvwChild, "EMSR128", (i + 1) & ".รายงานหมายเลขเครื่องจักรกล เรียงตามกลุ่มเครื่องจักร"
      i = i + 1
      
      '14*** 11/02/2006
      .Nodes.Add "EMSS126", tvwChild, "EMSR129", (i + 1) & ".รายงานหมายเลขเครื่องจักรกล เรียงตามศูนย์เครื่องจักรกลต้นสังกัด"
      i = i + 1
      
      .Nodes.Add "EMSS126", tvwChild, "EMSR130", (i + 1) & ".รายงานการ Lock เครื่องจักรกล"
      i = i + 1
      
      .Nodes.Add "EMSS126", tvwChild, "EMSR136", (i + 1) & ".รายงานทะเบียนหนังสือส่ง - รับงานประกันภัย"
      i = i + 1
      
       .Nodes.Add "EMSS126", tvwChild, "EMSR137", (i + 1) & ".รายงานหมายเลขเครื่องยนต์ไม่ตรงกับที่จดทะเบียนครั้งแรก"
      i = i + 1
      
      treeReport.Nodes(1).Expanded = True
    
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReportIn_Buget")
   Err.Raise gErrhandler.LastErrNo, "LoadReportIn_Buget", gErrhandler.LastErrMsg
End Sub
'//** ส่วนวิชาการ
Private Sub LoadReport()
On Error GoTo ErrHandle
Dim i As Long

   Call SetHideFra
   i = 0
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "EMSS126", "รายงานเครื่องจักรกล"
   
   With treeReport
   
        '18***
         .Nodes.Add "EMSS126", tvwChild, "EMSR118", (i + 1) & ".บัญชีรถตาม พ.ร.บ. รถยนต์ เรียงตามหมายเลขทะเบียน"
         i = i + 1
         
        '7***
         .Nodes.Add "EMSS126", tvwChild, "EMSR107", (i + 1) & ".บัญชีรถตาม พ.ร.บ. รถยนต์"
         i = i + 1
         
         '8***
         .Nodes.Add "EMSS126", tvwChild, "EMSR108", (i + 1) & ".บัญชีรถตาม พ.ร.บ. รถยนต์ทั้งหมด แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
         i = i + 1
         
'        '19***
'         .Nodes.Add "EMSS126", tvwChild, "EMSR119", (i + 1) & ".บัญชีรถตาม พ.ร.บ. รถยนต์ อายุเกิน 7 ปี เรียงตามหมายเลขรหัสกรม แยกตามหน่วยงาน"
'         i = i + 1

         
         '9***
         .Nodes.Add "EMSS126", tvwChild, "EMSR109", (i + 1) & ".บัญชีทะเบียนรถตามเดือนที่สิ้นอายุภาษี "
         i = i + 1
         
         '10***
         '.Nodes.Add "EMSS126", tvwChild, "EMSR110", (i + 1) & ".บัญชีทะเบียนรถตาม พ.ร.บ. รถยนต์ แยกตามวันจดทะเบียน"
         'i = i + 1
         
        '11***
         .Nodes.Add "EMSS126", tvwChild, "EMSR111", (i + 1) & ".บัญชีทะเบียนรถ แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
         i = i + 1
         
         '20***
         .Nodes.Add "EMSS126", tvwChild, "EMSR120", (i + 1) & ".บัญชีรถตาม พ.ร.บ. ขนส่งทางบก เรียงตามหมายเลขทะเบียน"
         i = i + 1

        '12***
         .Nodes.Add "EMSS126", tvwChild, "EMSR112", (i + 1) & ".บัญชีรถตาม  พ.ร.บ. ขนส่งทางบกทั้งหมด "
         i = i + 1
         
         '16***
         .Nodes.Add "EMSS126", tvwChild, "EMSR116", (i + 1) & ".บัญชีรถตาม พ.ร.บ. ขนส่งทางบกทั้งหมด แยกตามงวดภาษี"
         i = i + 1
         
        '13***
         .Nodes.Add "EMSS126", tvwChild, "EMSR113", (i + 1) & ".บัญชีรถตาม พ.ร.บ. ขนส่งทางบกทั้งหมด เรียงตามหมายเลขรหัสกรม แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
         i = i + 1

         '14***
         .Nodes.Add "EMSS126", tvwChild, "EMSR114", (i + 1) & ".บัญชีรถที่จะต้องจดทะเบียนเปลี่ยน พ.ร.บ. เรียงตามหมายเลขทะเบียน"
         i = i + 1
         
         '15***
         .Nodes.Add "EMSS126", tvwChild, "EMSR115", (i + 1) & ".บัญชีรถที่จะต้องจดทะเบียนเปลี่ยน พ.ร.บ. เรียงตามหมายเลขรหัสกรม แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
         i = i + 1
         
         '16***
         .Nodes.Add "EMSS126", tvwChild, "EMSR121", (i + 1) & ".บัญชีหมายเลขรหัสกรมฯ"
         i = i + 1
         
         
         '17***
         .Nodes.Add "EMSS126", tvwChild, "EMSR122", (i + 1) & ".บัญชีหมายเลขรหัสกรมฯ (แสดงศูนย์เครื่องจักรกลต้นสังกัด)"
         i = i + 1
         
         '18***
         .Nodes.Add "EMSS126", tvwChild, "EMSR127", (i + 1) & ".รายงานสรุปการใช้งานเครื่องจักรรายเดือน"
         i = i + 1
         
         '13*** 11/02/2006
         .Nodes.Add "EMSS126", tvwChild, "EMSR128", (i + 1) & ".รายงานหมายเลขเครื่องจักรกล เรียงตามกลุ่มเครื่องจักร"
         i = i + 1
         
         '14*** 11/02/2006
         .Nodes.Add "EMSS126", tvwChild, "EMSR129", (i + 1) & ".รายงานหมายเลขเครื่องจักรกล เรียงตามศูนย์เครื่องจักรกลต้นสังกัด"
         i = i + 1
         
         .Nodes.Add "EMSS126", tvwChild, "EMSR131", (i + 1) & ".รายงานบัญชีรถ ขออนุมัติจัดทำประกันภัย"
         i = i + 1
         
         .Nodes.Add "EMSS126", tvwChild, "EMSR133", (i + 1) & ".รายงานเครื่องจักรกลที่ไม่ได้รับการต่ออายุภาษี"
         i = i + 1
         
         .Nodes.Add "EMSS126", tvwChild, "EMSR134", (i + 1) & ".รายงานบัญชีรถ แยกตามเดือนที่สิ้นอายุภาษี"
         i = i + 1
         
         .Nodes.Add "EMSS126", tvwChild, "EMSR139", (i + 1) & ".รายงานการแจ้งหยุดใช้รถ"
         i = i + 1
         
         .Nodes.Add "EMSS126", tvwChild, "EMSR140", (i + 1) & ".รายงานแสดงเครื่องจักรกลที่ต้องต่อประกัน"
         i = i + 1
                  
   End With
   treeReport.Nodes(1).Expanded = True 'แสดงทั้งหมด ของ Tree
   
      
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   Err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub Num_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   frmEMSS128.Show 1
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Num_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetUI_Frmload()
         mLock.UnlockUI
         chkToFile.value = CHK_FALSE
         mLock.LockUI
         chkToFile.enabled = False
         cmdToFile.enabled = False
         txtToFile.Text = ""
'         cmdPreview.Enabled = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray_Lock = Nothing
   Set frmEMSS126 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub MskDoh_id_GotFocus()
On Error GoTo ErrHandle
Dim aa As String
   aa = Format_Machine(mskDoh_id.Text)
   If Trim$(aa) <> gConstMachineFormat9 Then
      Call SetHighLightMaskEdBox(mskDoh_id)
   ElseIf Trim$(aa) <> gConstMachineFormat8 Then
      Call SetHighLightMaskEdBox(mskDoh_id)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDoh_id_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
'   If KeyAscii = 13 Then
'      If mskDoh_id = gConstMachineFormat8 Then
'         GoTo BEFORE_EXIT
'      End If
'      If Not Validate_MskMachine(mskDoh_id, , "รหัสหมายเลขเครื่องจักร") Then mLock.UnlockUI: mskDoh_id.SetFocus: GoTo BEFORE_EXIT
'      If Not Get_DohID(mskDoh_id, mDoh_ID, "รหัสหมายเลขเครื่องจักร") Then mLock.UnlockUI: mskDoh_id.SetFocus: GoTo BEFORE_EXIT
'   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskOrgCode117_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg_Desc117(Index).Text = ""
   mORGID117(Index) = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode117_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode117_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode117(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode117_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode117_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
   If KeyAscii = 13 Then
      If mskOrgCode117(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCode117(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode117(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgCode117(Index), pOrgName, mORGID117(Index), "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode117(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrg_Desc117(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode117_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode132_Change(Index As Integer)
On Error GoTo ErrHandle
   txtOrg_Desc132(Index).Text = ""
   mORGID132(Index) = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode132_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode132_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If Trim$(mskOrgCode132(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgCode132(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode132_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode132_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
   If KeyAscii = 13 Then
      If mskOrgCode132(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCode132(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgCode132(Index), pOrgName, mORGID132(Index), "ศูนย์เครื่องจักรกลต้นสังกัด") Then
         mLock.UnlockUI: mskOrgCode132(Index).SetFocus: GoTo BEFORE_EXIT
      End If
      txtOrg_Desc132(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode132_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode140_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg_Desc140(Index).Text = ""
   mORGID140(Index) = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode140_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode140_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode140(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode140_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode140_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
   If KeyAscii = 13 Then
      If mskOrgCode140(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCode140(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode140(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgCode140(Index), pOrgName, mORGID140(Index), "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode140(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrg_Desc140(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode140_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg_Desc(Index).Text = ""
   mOrgId = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If Trim$(mskOrgid(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String

   If KeyAscii = 13 Then
      If mskOrgid(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid(Index), pOrgName, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrg_Desc(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid104_Change(Index As Integer)
On Error GoTo ErrHandle
'   If mskOrgid104(index) = gConstOrgFormat Then
      txtOrg_Desc104(Index).Text = ""
      If Index = 0 Then
         mOrgcodeF104_fr = ""
      Else
         mOrgcodeF104_to = ""
      End If
'   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid104_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid104_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If Trim$(mskOrgid104(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid104(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid104_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid104_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
Dim strOrgid As String
   If KeyAscii = 13 Then
      
      If mskOrgid104(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid104(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid104(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid104(Index), pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid104(Index).SetFocus: GoTo BEFORE_EXIT
      If Index = 0 Then
         mOrgcodeF104_fr = strOrgid
      Else
         mOrgcodeF104_to = strOrgid
      End If
      txtOrg_Desc104(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid104_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid123_Change()
On Error GoTo ErrHandle
   txtDescOrg123.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid123_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid123_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrgid123)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid123_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid123_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim pOrgName As String
Dim strOrgid As String
   If KeyAscii = 13 Then
      
      If mskOrgid123 = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid123, , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid123.SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid123, pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid123.SetFocus: GoTo BEFORE_EXIT
      mOrgId = strOrgid
      txtDescOrg123.Text = pOrgName
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid123_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid124_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescOrg124(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid124_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid124_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrgid124(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid124_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid124_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim pOrgName As String
Dim strOrgid As String
   If KeyAscii = 13 Then
      
      If mskOrgid124(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid124(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid124(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid124(Index), pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid124(Index).SetFocus: GoTo BEFORE_EXIT
      If Index = 0 Then
         mOrgcodeF104_fr = strOrgid
      Else
         mOrgcodeF104_to = strOrgid
      End If
      txtDescOrg124(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid124_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid126_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescOrg126(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid126_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskOrgid126_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrgid126(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid126_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid126_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim pOrgName As String
Dim strOrgid As String
   If KeyAscii = 13 Then
      
      If mskOrgid126(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid126(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid126(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid126(Index), pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid126(Index).SetFocus: GoTo BEFORE_EXIT
      If Index = 0 Then
         mOrgcodeF104_fr = strOrgid
      Else
         mOrgcodeF104_to = strOrgid
      End If
      txtDescOrg126(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid126_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid129_Change(Index As Integer)
On Error GoTo ErrHandle

   txtDescOrg129(Index).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid129_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid129_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgid129(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid129_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub mskOrgid129_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim pOrgName As String

   If KeyAscii = 13 Then
      If mskOrgid129(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid129(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid129(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid129(Index), pOrgName, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid129(Index).SetFocus: GoTo BEFORE_EXIT
      txtDescOrg129(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid129_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid130_Change(Index As Integer)
On Error GoTo ErrHandle

      txtOrg_Desc130(Index).Text = ""
'      If index = 0 Then
'         mOrgcodeF104_fr = ""
'      Else
'         mOrgcodeF104_to = ""
'      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid130_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid130_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If Trim$(mskOrgid130(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid130(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid130_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid130_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
Dim strOrgid As String
   If KeyAscii = 13 Then
      
      If mskOrgid130(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid130(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid130(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid130(Index), pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid130(Index).SetFocus: GoTo BEFORE_EXIT
      If Index = 0 Then
         mOrgcodeF104_fr = strOrgid
      Else
         mOrgcodeF104_to = strOrgid
      End If
      txtOrg_Desc130(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid130_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid131_Change(Index As Integer)
On Error GoTo ErrHandle

      txtOrg_Desc131(Index).Text = ""
      If Index = 0 Then
         mOrgcodeF104_fr = ""
      Else
         mOrgcodeF104_to = ""
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid131_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid131_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If Trim$(mskOrgid131(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid131(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid131_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid131_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
Dim strOrgid As String
   If KeyAscii = 13 Then
      
      If mskOrgid131(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid131(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid131(Index), pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(Index).SetFocus: GoTo BEFORE_EXIT
      If Index = 0 Then
         mOrgcodeF104_fr = strOrgid
      Else
         mOrgcodeF104_to = strOrgid
      End If
      txtOrg_Desc131(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid131_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid133_Change(Index As Integer)
On Error GoTo ErrHandle

      txtOrg_Desc133(Index).Text = ""
      If Index = 0 Then
         mOrgcodeF104_fr = ""
      Else
         mOrgcodeF104_to = ""
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid133_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid133_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If Trim$(mskOrgid133(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid133(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid133_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid133_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
Dim strOrgid As String
   If KeyAscii = 13 Then
      
      If mskOrgid133(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid133(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid133(Index), pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(Index).SetFocus: GoTo BEFORE_EXIT
      If Index = 0 Then
         mOrgcodeF104_fr = strOrgid
      Else
         mOrgcodeF104_to = strOrgid
      End If
      txtOrg_Desc133(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid133_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid111_Change(Index As Integer)
On Error GoTo ErrHandle

      txtOrg_Desc111(Index).Text = ""
      If Index = 0 Then
         mOrgcodeF111_fr = ""
      Else
         mOrgcodeF111_to = ""
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid111_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid111_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If Trim$(mskOrgid111(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid111(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid111_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid111_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
Dim strOrgid As String
   If KeyAscii = 13 Then
      
      If mskOrgid111(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid111(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid111(Index), pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(Index).SetFocus: GoTo BEFORE_EXIT
      If Index = 0 Then
         mOrgcodeF111_fr = strOrgid
      Else
         mOrgcodeF111_to = strOrgid
      End If
      txtOrg_Desc111(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid111_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid134_Change(Index As Integer)
On Error GoTo ErrHandle

      txtOrg_Desc134(Index).Text = ""
      If Index = 0 Then
         mOrgcodeF104_fr = ""
      Else
         mOrgcodeF104_to = ""
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid134_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid134_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If Trim$(mskOrgid134(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid134(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid134_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid134_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
Dim strOrgid As String
   If KeyAscii = 13 Then
      
      If mskOrgid134(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid134(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid134(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid134(Index), pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid134(Index).SetFocus: GoTo BEFORE_EXIT
      If Index = 0 Then
         mOrgcodeF104_fr = strOrgid
      Else
         mOrgcodeF104_to = strOrgid
      End If
      txtOrg_Desc134(Index).Text = pOrgName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid134_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid136_Change(Index As Integer)
On Error GoTo ErrHandle

      txtOrg_Desc136(Index).Text = ""
       
      Select Case Index
         Case 0
            mOrgcodeF104_fr = ""
         Case 1
            mOrgcodeF104_to = ""
         Case 2
            mOrgcodeF136_Receipt_From = ""
         Case 3
            mOrgcodeF136_Receipt_To = ""
      End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid136_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid136_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If Trim$(mskOrgid136(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid136(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid136_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid136_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle

   Dim pOrgName As String
   Dim strOrgid As String
   
   If KeyAscii = 13 Then
   
      If mskOrgid136(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Org(mskOrgid136(Index), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(Index).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgid136(Index), pOrgName, strOrgid, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(Index).SetFocus: GoTo BEFORE_EXIT
      
      Select Case Index
         Case 0
            mOrgcodeF104_fr = strOrgid
         Case 1
            mOrgcodeF104_to = strOrgid
         Case 2
            mOrgcodeF136_Receipt_From = strOrgid
         Case 3
            mOrgcodeF136_Receipt_To = strOrgid
      End Select
      
      txtOrg_Desc136(Index).Text = pOrgName
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid136_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptType123_Click(Index As Integer)
On Error GoTo ErrHandle
   
   If Index = 0 Then
      
'      Label38.Caption = "รหัสสภาพดัชนี"
'      txtEq_ind123(0).Text = ""
'      txtEq_ind123(1).Text = ""
'      txtEq_ind123(0).InputStyle = eNumberOnly
'      txtEq_ind123(1).InputStyle = eNumberOnly
   Else
'      Label38.Caption = "สถานะเครื่องจักร"
'      txtEq_ind123(0).Text = ""
'      txtEq_ind123(1).Text = ""
'      txtEq_ind123(0).InputStyle = eUpperCase
'      txtEq_ind123(1).InputStyle = eUpperCase
   End If

BEFORE_EXIT:

   Exit Sub
ErrHandle:

   Call gErrhandler.LogError(MODULE_NAME, "OptType123_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptType126_Click(Index As Integer)
On Error GoTo ErrHandle
   
   If Index = 0 Then
      Label18.Caption = "รหัสสภาพดัชนี"
      txtEq_ind126(0).Text = ""
      txtEq_ind126(1).Text = ""
      txtEq_ind126(0).InputStyle = eNumberOnly
      txtEq_ind126(1).InputStyle = eNumberOnly
   Else
      Label18.Caption = "สถานะเครื่องจักร"
      txtEq_ind126(0).Text = ""
      txtEq_ind126(1).Text = ""
      txtEq_ind126(0).InputStyle = eUpperCase
      txtEq_ind126(1).InputStyle = eUpperCase
   End If

BEFORE_EXIT:

   Exit Sub
ErrHandle:

   Call gErrhandler.LogError(MODULE_NAME, "OptType126_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub mskOrgid_Change()
'On Error GoTo ErrHandle
'
'   txtOrg_Desc.Text = ""
'   mOrgID = ""
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub mskOrgid_GotFocus()
'On Error GoTo ErrHandle
'
'   If Trim$(mskOrgid.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'
'
'Private Sub mskOrgid_KeyPress(KeyAscii As Integer)
'On Error GoTo ErrHandle
'Dim pOrgName As String
'
'   If KeyAscii = 13 Then
'      If mskOrgid = gConstOrgFormat Then
'         GoTo BEFORE_EXIT
'      End If
'      If Not Validate_Org(mskOrgid, , "หน่วยงานต้นสังกัด") Then mLock.UnlockUI: mskOrgid.SetFocus: GoTo BEFORE_EXIT
'      If Not Get_Org(mskOrgid, pOrgName, mOrgID, "หน่วยงานต้นสังกัด") Then mLock.UnlockUI: mskOrgid.SetFocus: GoTo BEFORE_EXIT
'      txtOrg_Desc.Text = pOrgName
'   End If
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid_KeyPress")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub optUsage11_Click(Index As Integer)
   
   With txtUsage11
      .Item(1).enabled = False
      .Item(2).enabled = False
      .Item(1).Text = ""
      .Item(2).Text = ""
      If Index > 0 Then
         .Item(Index).enabled = True
         .Item(Index).SetFocus
      End If
   End With

End Sub

Private Sub SetHideFra()
On Error GoTo ErrHandle
Dim i As Integer
   
   fraCondition.Visible = False
   franame.Visible = True
   For i = 0 To fraReport.UBound  '22
      fraReport(i).Top = 1600
      fraReport(i).left = 5850 '6500
      fraReport(i).Visible = False
   Next
      fraReport(8).Caption = ""
      fraReport(8).BorderStyle = 0
      
      fraReport(9).Height = 2835
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHideFra")
   Err.Raise gErrhandler.LastErrNo, "SetHideFra", gErrhandler.LastErrMsg
End Sub

Private Sub TreenReportClick()
On Error GoTo ErrHandle
  
   'ซ่อน
   Call SetHideFra
   
  
   mCurent_key_Report = treeReport.SelectedItem.key
   cmdPrint.enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPreview.enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPrint.enabled = cBoolTag(treeReport.SelectedItem.tag)
   
   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
   
      Case "EMSF104" 'รายงานครุภัณฑ์
      
         
         fraCondition.Visible = True
         fraReport(11).Visible = True
         fraReport(11).Top = 1200
         fraReport(11).BackColor = &HC0FFFF
         fraReport(11).Height = 1725
         fraReport(11).Width = 5505
         fraReport(11).Caption = ""
                                  
         txtBudgetYr(2).Text = (CInt(gUser.Default_Budget_Year) - 1)  'for BUDGET YEAR
         mskOrgid104(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc104(0).Text = gUser.org_name ' ORG_NAME
         
         mskOrgid104(1).Mask = "###-##"
         mskOrgid104(1).Text = gConstOrgFormat
         mLock.UnlockUI
         txtBudgetYr(2).SetFocus

   
      Case "EMSR101" 'รายงานทะเบียนคุมทรัพย์สิน
      
         fraCondition.Visible = True
         fraReport(7).Visible = True
         fraReport(7).Top = 1200
         fraReport(7).Caption = ""
         fraReport(7).BackColor = &HC0FFFF
         
         mskDoh_id.Mask = GetDohMask
         
         mLock.UnlockUI
         mskDoh_id.SetFocus
         
        
      Case "EMSR102" 'รายงานค่าเสื่อม
            
         fraCondition.Visible = True
         optIn.Visible = True
         optIn.value = True
         optOut.Visible = True
         optIn.Caption = "เครื่องจักรให้เช่า"
         optOut.Caption = "เครื่องจักรสนับสนุน"
         
         fraReport(8).Visible = True
         fraReport(8).Top = 1200

         fraReport(10).Visible = True
         fraReport(10).Top = 2400
         
         txtBudgetYr(3).Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         
         txtEN_idfrom(0).Text = ""
         txtEN_idto(0).Text = ""
         mLock.UnlockUI
         'cboBgType.listindex = 2
         txtBudgetYr(3).SetFocus
         
      Case "EMSR103"
         fraCondition.Visible = True
         optIn.Visible = True
         optIn.value = True
         optOut.Visible = True
         optIn.Caption = "เครื่องจักรให้เช่า"
         optOut.Caption = "เครื่องจักรสนับสนุน"
         fraReport(24).Visible = True
         fraReport(24).Top = 2400
         fraReport(24).Caption = ""
         fraReport(24).BackColor = &HC0FFFF
         
         
         txtBudgetYearR103.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         
         cboMonth103.listindex = -1
         cboOrgTask.listindex = -1
         fraReport(8).Visible = True
         fraReport(8).Top = 1200
         'cboBgType.listindex = 2
         mLock.UnlockUI
         txtBudgetYearR103.SetFocus
         
         
      Case "EMSR105"
      
         fraCondition.Visible = True
         fraReport(12).Visible = True
         fraReport(12).Top = 1200
         fraReport(12).Caption = ""
         fraReport(12).BackColor = &HC0FFFF
         
         txtBudgetYr(1).Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrgid(2).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc(2).Text = gUser.org_name ' ORG_NAME
         
         txtEN_idfrom(1).Text = ""
         txtEN_idto(1).Text = ""
         mLock.UnlockUI
         txtBudgetYr(1).SetFocus
         
         
      Case "EMSR106"
      
         fraCondition.Visible = True
         fraReport(0).Visible = True
         txtEN_idfrom(2).Text = ""
         txtEN_idto(2).Text = ""
         mLock.UnlockUI
         txtEN_idfrom(2).SetFocus
         
         
      Case "EMSR107" 'รายงาน บัญชีตาม พ.ร.บ.รถยนต์ทั้งหมด
         
         fraReport(3).Top = 1200
         fraCondition.Visible = True
         fraReport(3).Visible = True
         fraReport(3).Caption = ""
         fraReport(3).BackColor = &HC0FFFF
         
         
         'ข้อมูลในการเรียง
         cboSort.Clear
         cboSort.AddItem "เรียงตามหมายเลขตัวรถ"
         cboSort.AddItem "เรียงตามหมายเลขเครื่องยนต์"
         cboSort.listindex = 0
         mLock.UnlockUI
         cboSort.SetFocus
         
      Case "EMSR108"
         fraCondition.Visible = True
         fraReport(9).Top = 1200
         fraCondition.Visible = True
         fraReport(9).Visible = True   ' txtorgID ,cmdorgID
         grdData108.Visible = True
         Label54.Visible = True
         chk108.Visible = True
         fraReport(9).Height = 2835
         mskOrgid(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc(0).Text = gUser.org_name ' ORG_NAME
         
                  
         fraReport(6).Top = 4200
         fraCondition.Visible = True
         fraReport(6).Visible = True    'optUsage11(0,1,2)  ,txtUsage11(0,1)
         optUsage11(0).value = True
         
         Call InitGrid_Register_Type(grdData108, mCGridEX_RegisterType, mCArray_RegisterType)
         Call LoadDataRegisterType
         
         mLock.UnlockUI
         mskOrgid(0).SetFocus
         
      Case "EMSR109"
      
         fraCondition.Visible = True
         fraReport(4).Visible = True
         fraReport(4).Top = 1200
         Call ADDTAX_DATE_REPORT(frmEMSS126, 1)
                
         txtrecordDesc(1).Text = ""
         
         fraReport(6).Top = 4200
         fraReport(6).Visible = True
         optUsage11(0).value = True
         
         Call InitGrid_Register_Type(grdData109, mCGridEX_RegisterType, mCArray_RegisterType)
         Call LoadDataRegisterType
         
         mLock.UnlockUI
         chk109.SetFocus
        
      'Case "EMSR110"
         'fraCondition.Visible = True
      Case "EMSR111" 'รายงาน บัญชีตาม พ.ร.บ.รถยนต์ทั้งหมด
         fraCondition.Visible = True
         fraReport(5).Visible = True
         fraReport(5).Top = 1200
         
         mskOrgid111(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc111(0).Text = gUser.org_name ' ORG_NAME

         'txtrecordDesc(0).Text = ""
         
         fraReport(6).Top = 4300
         fraReport(6).Visible = True
         optUsage11(0).value = True
         
         Call InitGrid_Register_Type(grdData111, mCGridEX_RegisterType, mCArray_RegisterType)
         Call LoadDataRegisterType
         
         mLock.UnlockUI
         
        
       Case "EMSR112" 'รายงาน บัญชีตาม พ.ร.บ.รถยนต์ทั้งหมด
       
         fraCondition.Visible = True
         fraReport(3).Visible = True
         fraReport(3).Top = 1100
         fraReport(3).Caption = ""
         fraReport(3).BackColor = &HC0FFFF
         
         'ข้อมูลในการเรียง
         cboSort.Clear
         cboSort.AddItem "เรียงตามหมายเลขตัวรถ"
         cboSort.AddItem "เรียงตามหมายเลขเครื่องยนต์"
         cboSort.listindex = 0
         mLock.UnlockUI
         cboSort.SetFocus
         
           
      Case "EMSR113"
         fraCondition.Visible = True
         fraReport(9).Visible = True
         fraReport(9).Top = 1200
         fraReport(9).Height = 800
         fraReport(9).Caption = ""
         fraReport(9).BackColor = &HC0FFFF
         
         Label54.Visible = False
         chk108.Visible = False
         grdData108.Visible = False
         
         mskOrgid(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc(0).Text = gUser.org_name ' ORG_NAME
         
'
'         Call InitGrid_Register_Type(grdData108, mCGridEX_RegisterType, mCArray_RegisterType)
'         Call LoadDataRegisterType
'
         mLock.UnlockUI
         mskOrgid(0).SetFocus
         
         
         
      Case "EMSR114"
         fraCondition.Visible = True
'         Call AddTaxDate(frmEMSS126)
      Case "EMSR115"
         fraCondition.Visible = True
         fraReport(9).Visible = True
         fraReport(9).Top = 1200
         fraReport(9).Height = 800
         fraReport(9).Caption = ""
         fraReport(9).BackColor = &HC0FFFF
         
         Label54.Visible = False
         chk108.Visible = False
         grdData108.Visible = False
         
         mskOrgid(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc(0).Text = gUser.org_name ' ORG_NAME
         
         
         mLock.UnlockUI
         mskOrgid(0).SetFocus
         
         
      Case "EMSR116"
      
         fraCondition.Visible = True
         fraReport(13).Visible = True
         fraReport(13).Top = 1200
         fraReport(13).Caption = ""
         fraReport(13).BackColor = &HC0FFFF
         
         Call ADDTAX_DATE_REPORT(frmEMSS126, 0)
         
         
         mskOrgid(3).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc(3).Text = gUser.org_name ' ORG_NAME
         
         
         mLock.UnlockUI
         cboTax_Date(0).SetFocus
         
      Case "EMSR117" 'รายงานค่าเสื่อมแยกตามหน่วยงาน
         
         fraCondition.Visible = True
         optIn.value = True
         fraReport(2).Visible = True
         fraReport(2).Top = 2600
         
         fraReport(8).Visible = True
         fraReport(8).Top = 1200
         
         txtBudgetYr1.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrgCode117(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc117(0).Text = gUser.org_name ' ORG_NAME
       
         optIn.Caption = "เครื่องจักรให้เช่า"
         optOut.Caption = "เครื่องจักรสนับสนุน"
         'cboBgType.listindex = 2
         
         mLock.UnlockUI
         txtBudgetYr1.SetFocus
         
      Case "EMSR118"
         fraCondition.Visible = True
      
      Case "EMSR120"
         fraCondition.Visible = True
         
      Case "EMSR121"
         fraCondition.Visible = True
         fraReport(14).Visible = True
         fraReport(14).Top = 1200
         fraReport(14).Caption = ""
         fraReport(14).BackColor = &HC0FFFF
         
         txtCon_no.Text = ""
         mLock.UnlockUI
         txtCon_no.SetFocus
      
      Case "EMSR122"
         fraCondition.Visible = True
         fraReport(14).Visible = True
         fraReport(14).Top = 1200
         fraReport(14).Caption = ""
         fraReport(14).BackColor = &HC0FFFF
         
         txtCon_no.Text = ""
         mLock.UnlockUI
         txtCon_no.SetFocus
         
      Case "EMSR123"
         fraCondition.Visible = True
'         fraReport(12).Visible = True
'         fraReport(12).Top = 1200
         fraReport(17).Visible = True
         fraReport(17).Top = 1200
         fraReport(17).Caption = ""
         fraReport(17).BackColor = &HC0FFFF
           
         txtBudgetYr123.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrgid123.Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtDescOrg123.Text = gUser.org_name ' ORG_NAME
         
         txtEq_Type123(0).Text = ""
         txtEq_Type123(1).Text = ""
         txtCon_no.Text = ""
         mLock.UnlockUI
         txtBudgetYr123.SetFocus
         
         
      Case "EMSR124"
      
         fraCondition.Visible = True
         fraReport(16).Visible = True
         fraReport(16).Top = 1200
         fraReport(16).Caption = ""
         fraReport(16).BackColor = &HC0FFFF
         
         
         txtYear124.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrgid124(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtDescOrg124(0).Text = gUser.org_name ' ORG_NAME
         
         mskOrgid124(1).Mask = "###-##"
         mskOrgid124(1).Text = gConstOrgFormat
         
         txtDescOrg124(1).Text = ""
         mLock.UnlockUI
         txtYear124.SetFocus
         
      Case "EMSR125"
         fraCondition.Visible = True
         fraReport(18).Visible = True
         fraReport(18).Top = 1200
         fraReport(18).Caption = ""
         fraReport(18).BackColor = &HC0FFFF
         txtCon_no.Text = ""
         
         txtBudgetYr125.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         
         mLock.UnlockUI
         txtBudgetYr125.SetFocus
         
               
      Case "EMSR126"
         fraCondition.Visible = True
         fraReport(15).Visible = True
         fraReport(15).Top = 1200
         fraReport(15).Caption = ""
         fraReport(15).BackColor = &HC0FFFF
         
         txtYear126.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrgid126(0).Mask = "###-##"
         mskOrgid126(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtDescOrg126(0).Text = gUser.org_name ' ORG_NAME
         
         
         txtEq_ind126(0).Text = ""
         txtEq_ind126(1).Text = ""
         txtEq_Type126(0).Text = ""
         txtEq_Type126(1).Text = ""
 
         mskOrgid126(1).Mask = "###-##"
         mskOrgid126(1).Text = gConstOrgFormat

         txtDescOrg126(1).Text = ""
         mLock.UnlockUI
         txtYear126.SetFocus
         
      Case "EMSR127"
         fraCondition.Visible = True
         fraReport(19).Visible = True
         fraReport(19).Top = 1200
         fraReport(19).Caption = ""
         fraReport(19).BackColor = &HC0FFFF
         
         'ประเภทเงิน
         
         txtBudgetYr_new.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrgid(4).Mask = "###-##"
         mskOrgid(4).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc(4).Text = gUser.org_name ' ORG_NAME
         
         cboMonth(0).listindex = -1

         txtEN_idfrom_new.Text = ""
         txtEN_idto_new.Text = ""
         mLock.UnlockUI
         txtBudgetYr_new.SetFocus
         
      Case "EMSR128"
         fraCondition.Visible = True
         fraReport(20).Visible = True
         fraReport(20).Top = 1200
         fraReport(20).Caption = ""
         fraReport(20).BackColor = &HC0FFFF
         
         'ประเภทเงิน
         txtEqTypeCode20_From.Text = ""
         txtEqTypeCode20_To.Text = ""
         txtEqTypeCode20_From.TabIndex = 0
         txtEqTypeCode20_To.TabIndex = 1
         mLock.UnlockUI
         txtEqTypeCode20_From.SetFocus
      
      Case "EMSR129"
          fraCondition.Visible = True
         fraReport(21).Visible = True
         fraReport(21).Top = 1200
         fraReport(21).Caption = ""
         fraReport(21).BackColor = &HC0FFFF
      
         'ประเภทเงิน
         mskOrgid129(0).Mask = "###-##"
         mskOrgid129(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtDescOrg129(0).Text = gUser.org_name ' ORG_NAME
         
         mskOrgid129(1).Mask = "###-##"
         mskOrgid129(1).Text = gConstOrgFormat
         txtDescOrg129(1).Text = ""
         
         mskOrgid129(0).TabIndex = 0
         mskOrgid129(1).TabIndex = 1
         
         cmdOrg_ID129(0).TabStop = False
         cmdOrg_ID129(1).TabStop = False
         
         mLock.UnlockUI
         mskOrgid129(0).SetFocus
               
      Case "EMSR130"
      
         fraCondition.Visible = True
         fraReport(22).Visible = True
         fraReport(22).Top = 1200
         fraReport(22).Caption = ""
         fraReport(22).BackColor = &HC0FFFF
   
         txtYear130.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
         mskOrgid130(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc130(0).Text = gUser.org_name ' ORG_NAME
              
         mskOrgid130(1).Text = gConstOrgFormat
        
         mskDate(0).Text = gConstMskDate
         mskDate(1).Text = gConstMskDate

         Call LoadDataReason
               
         txtYear130.TabIndex = 0
         cboLock.TabIndex = 1
         mskDate(0).TabIndex = 2
         cmdDate(0).TabIndex = 3
         mskDate(1).TabIndex = 4
         cmdDate(1).TabIndex = 5
         mskOrgid130(0).TabIndex = 6
         cmdOrg_ID130(0).TabIndex = 7
         mskOrgid130(1).TabIndex = 8
         cmdOrg_ID130(1).TabIndex = 9
               
      Case "EMSR131"
                  
         fraCondition.Visible = True
         fraReport(23).Visible = True
         fraReport(23).Top = 1200
         fraReport(23).Caption = ""
         fraReport(23).BackColor = &HC0FFFF
   
         mskOrgid131(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc131(0).Text = gUser.org_name ' ORG_NAME
         
         mskOrgid131(1).Text = gConstOrgFormat
        
         mskDate(2).Text = gConstMskDate
         mskDate(3).Text = gConstMskDate

         Call LoadDataStatus
               
         mskOrgid131(0).TabIndex = 0
         cmdOrg_ID131(0).TabIndex = 1
         mskOrgid131(1).TabIndex = 2
         cmdOrg_ID131(1).TabIndex = 3
         txtEN_From.TabIndex = 4
         txtEN_To.TabIndex = 5
         mskDate(2).TabIndex = 6
         cmdDate(2).TabIndex = 7
         mskDate(3).TabIndex = 8
         cmdDate(3).TabIndex = 9
         cboStatus.TabIndex = 10

      Case "EMSR132"
        
         fraCondition.Visible = True
         optIn.Visible = True
         optIn.value = True
         optOut.Visible = True
         optIn.Caption = "เครื่องจักรให้เช่า"
         optOut.Caption = "เครื่องจักรสนับสนุน"
         
         mskOrgCode132(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc132(0).Text = gUser.org_name ' ORG_NAME
         txtBudgetYear132.Text = gUser.Default_Budget_Year 'for BUDGET YEAR
                 
         mskOrgCode132(1).Text = gConstOrgFormat
         
         mORGID132(0) = ""
         mORGID132(1) = ""
                         
         txtOrg_Desc132(1).Text = ""
         
         fraReport(8).Visible = True
         fraReport(8).Top = 1200
         fraReport(25).Visible = True
         fraReport(25).Top = 2600
         'cboBgType.listindex = 2
         mLock.UnlockUI
         txtBudgetYear132.SetFocus
                  
      Case "EMSR133"
               
         fraCondition.Visible = True
         fraReport(26).Visible = True
         fraReport(26).Top = 1200
         fraReport(26).Caption = ""
         fraReport(26).BackColor = &HC0FFFF
   
         mskOrgid133(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc133(0).Text = gUser.org_name ' ORG_NAME

         mskOrgid133(1).Text = gConstOrgFormat
        
         chkAll133.TabIndex = 0
         mskOrgid133(0).TabIndex = 1
         cmdOrg_ID133(0).TabIndex = 2
         mskOrgid133(1).TabIndex = 3
         cmdOrg_ID133(1).TabIndex = 4
         
         Call InitGrid_RegisterType
         Call LoadDataRegisterType
               
      Case "EMSR134"
      
         fraCondition.Visible = True
         fraReport(27).Visible = True
         fraReport(27).Top = 1200
         fraReport(27).Caption = ""
         
         fraReport(28).Top = 4800
         fraCondition.Visible = True
         fraReport(28).Visible = True
         optYear(0).value = True
      
         mskOrgid134(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc134(0).Text = gUser.org_name ' ORG_NAME
         
         mskOrgid134(1).Text = gConstOrgFormat
        
         chkAll134.TabIndex = 0
         cboMonth(1).TabIndex = 1
         cboMonth(2).TabIndex = 2
         mskOrgid134(0).TabIndex = 3
         cmdOrg_ID134(0).TabIndex = 4
         mskOrgid134(1).TabIndex = 5
         cmdOrg_ID134(1).TabIndex = 6
         optYear(0).TabIndex = 7
         optYear(1).TabIndex = 8
         optYear(2).TabIndex = 9
         txtYear(1).TabIndex = 10
         txtYear(2).TabIndex = 11
         
         Call initGrid_RegisterType134
         Call LoadDataRegisterType
      
      Case "EMSR135"
      
         fraCondition.Visible = True
         fraReport(29).Visible = True
         fraReport(29).Top = 1200
         fraReport(29).Caption = ""
         fraReport(29).BackColor = &HC0FFFF
         mskDOH135.Mask = GetDohMask
         
      Case "EMSR136"
      
         fraCondition.Visible = True
         fraReport(30).Visible = True
         fraReport(30).Top = 1200
         fraReport(30).Caption = ""
         fraReport(30).BackColor = &HC0FFFF
   
         mskOrgid136(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc136(0).Text = gUser.org_name ' ORG_NAME
         
'         mskOrgid136(2).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
'         txtOrg_Desc136(2).Text = gUser.Org_Name ' ORG_NAME

         txtYear136.Text = gUser.Default_Budget_Year
         mskOrgid136(1).Text = gConstOrgFormat
         mskOrgid136(3).Text = gConstOrgFormat
        
         cboMonth(3).TabIndex = 0
         txtYear136.TabIndex = 1
         mskOrgid136(0).TabIndex = 2
         cmdOrg_ID136(0).TabIndex = 3
         mskOrgid136(1).TabIndex = 4
         cmdOrg_ID136(1).TabIndex = 5
         mskOrgid136(2).TabIndex = 6
         cmdOrg_ID136(2).TabIndex = 7
         mskOrgid136(3).TabIndex = 8
         cmdOrg_ID136(3).TabIndex = 9
            
      Case "EMSR137"
         fraCondition.Visible = True
         fraReport(31).Visible = True
         fraReport(31).Top = 1200
         fraReport(31).Caption = ""
         fraReport(31).BackColor = &HC0FFFF
         'ประเภทเงิน
         txtEqTypeCode31_From.Text = ""
         txtEqTypeCode31_To.Text = ""
         txtEqTypeCode31_From.TabIndex = 0
         txtEqTypeCode31_To.TabIndex = 1
         mLock.UnlockUI
         txtEqTypeCode31_From.SetFocus
 
      Case "EMSR139"
         fraCondition.Visible = True
         fraReport(32).Visible = True
         fraReport(32).Top = 1200
         fraReport(32).Caption = ""
         fraReport(32).BackColor = &HC0FFFF
         
         'วันที่จำหน่าย
         mskDate(4).Text = gConstMskDate
         mskDate(5).Text = gConstMskDate
         mskDate(6).Text = gConstMskDate
         mskDate(7).Text = gConstMskDate
         
         cboStopUse.TabIndex = 0
         mskDate(4).TabIndex = 1
         mskDate(5).TabIndex = 2
         mskDate(6).TabIndex = 3
         mskDate(7).TabIndex = 4
         mLock.UnlockUI
         mskDate(4).SetFocus
         
         Call LoadDataStopUse
         cboStopUse.listindex = COL_STOP_USE.All
         
      Case "EMSR140"
      
         fraCondition.Visible = True
         fraReport(33).Visible = True
         fraReport(33).Top = 950
         Call ADDTAX_DATE_REPORT(frmEMSS126, 2)
         
         txtYear140.Text = ""
         
         fraReport(6).Top = 4800
         fraReport(6).Visible = True
         optUsage11(0).value = True
         
         chk140.value = False
         
         Call InitGrid_Register_Type(grdData140, mCGridEX_RegisterType, mCArray_RegisterType)
         Call LoadDataRegisterType
         
         cboClsInsurType.Clear
         cboClsInsurType.AddItem (modConstants.INSUR_CLS1_PRICE_NAME)
         cboClsInsurType.AddItem (modConstants.INSUR_CLS2_PRICE_NAME)
         cboClsInsurType.AddItem (modConstants.INSUR_CLS3_PRICE_NAME)
         cboClsInsurType.AddItem (modConstants.INSUR_CLS3_PRICE_PLUS_NAME)
         
         cboClsInsurType.listindex = -1
         chkInsurLaw.value = checked
         chkInsurCls.value = checked
         Call chkInsurCls_Click
         
         mskOrgCode140(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)  ' ORG_CODE
         txtOrg_Desc140(0).Text = gUser.org_name ' ORG_NAME
         mskOrgCode140(1).Text = gConstOrgFormat
         txtOrg_Desc140(1).Text = ""
         
         mLock.UnlockUI
         chk140.SetFocus
         
      Case Else
         mLock.UnlockUI
         chkToFile.value = Unchecked
         chkToFile.enabled = False
         mLock.LockUI
         cmdPreview.enabled = False
         cmdPrint.enabled = False
      
   End Select
   
'   If cborecord(0).Visible = True Then
'      'If FlagLoad_Record = False Then
'         If Not LoadDataRecord(0) Then ' load รหัสทะเบียน
'            FlagLoad_Record = False
'         Else
'            FlagLoad_Record = True
'         End If
'      'End If
'   ElseIf cborecord(1).Visible = True Then
'      'If FlagLoad_Record = False Then
'         If Not LoadDataRecord(1) Then ' load รหัสทะเบียน
'            FlagLoad_Record = False
'         Else
'            FlagLoad_Record = True
'         End If
'     ' End If
'   End If
   If fraCondition.Visible = True Then
      FlagSelectRpt = True
      
      mLock.UnlockUI
      chkToFile.value = Unchecked
      chkToFile.enabled = True
      mLock.LockUI
   End If
   
   lblReport.Caption = treeReport.SelectedItem.Text & Space(1) & "(" & mCurent_key_Report & ")" 'treeReport.SelectedItem.Key & ")"
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreenReportClick")
   Err.Raise gErrhandler.LastErrNo, "TreenReportClick", gErrhandler.LastErrMsg
End Sub

Private Function InitGrid_RegisterType() As Boolean
On Error GoTo ErrHandle

'   Dim m_ColCount As Long
'   Dim m_GXColumns() As GXColumn
'   Dim m_TotalWidth As Long
'   Set mCGridEX_RegisterType = New CGridEX
'   Set mCArray_RegisterType = New CgrdArray
'
'   Call Grid_Init_Default(grdData133, False, True, True)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส", 1, jgexAlignCenter)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทจดทะเบียน", 4, jgexAlignLeft)
'
'   m_TotalWidth = 5
'
'   Call modUtil.CrateGrid(grdData133, m_GXColumns, m_TotalWidth, 400)
'   Call mCArray_RegisterType.init(CONST_COL_COUNT_REGISTER_TYPE)
'   Call mCGridEX_RegisterType.InitObject(grdData133, mCArray_RegisterType, , False)
'
'   mCGridEX_RegisterType.AutoSortColumn = False
'   mCGridEX_RegisterType.NotColumnResize = True
'   grdData133.AllowEdit = True
'
   Call InitGrid_Register_Type(grdData133, mCGridEX_RegisterType, mCArray_RegisterType)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid_RegisterType")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function initGrid_RegisterType134() As Boolean
On Error GoTo ErrHandle

'   Dim m_ColCount As Long
'   Dim m_GXColumns() As GXColumn
'   Dim m_TotalWidth As Long
'   Set mCGridEX_RegisterType = New CGridEX
'   Set mCArray_RegisterType = New CgrdArray
'
'   Call Grid_Init_Default(grdData134, False, True, True)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส", 1, jgexAlignCenter)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทจดทะเบียน", 4, jgexAlignLeft)
'
'   m_TotalWidth = 5
'
'   Call modUtil.CrateGrid(grdData134, m_GXColumns, m_TotalWidth, 400)
'   Call mCArray_RegisterType.init(CONST_COL_COUNT_REGISTER_TYPE)
'   Call mCGridEX_RegisterType.InitObject(grdData134, mCArray_RegisterType, , False)
'
'   mCGridEX_RegisterType.AutoSortColumn = False
'   mCGridEX_RegisterType.NotColumnResize = True
'   grdData134.AllowEdit = True

   Call InitGrid_Register_Type(grdData134, mCGridEX_RegisterType, mCArray_RegisterType)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid_RegisterType134")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub chkAll133_Click()
On Error GoTo ErrHandle

   Dim i As Long
   If chkAll133.value = checked Then
      For i = 0 To grdData133.Rowcount
         mCArray_RegisterType(i, 0) = checked
      Next i
   Else
      For i = 0 To grdData133.Rowcount
         mCArray_RegisterType(i, 0) = Unchecked
      Next i
   End If
   
   mCGridEX_RegisterType.Rebind
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkAll133_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkAll134_Click()
On Error GoTo ErrHandle

   Dim i As Long
   
   If chkAll134.value = checked Then
      For i = 0 To grdData134.Rowcount
         mCArray_RegisterType(i, 0) = checked
      Next i
   Else
      For i = 0 To grdData134.Rowcount
         mCArray_RegisterType(i, 0) = Unchecked
      Next i
   End If
   
   mCGridEX_RegisterType.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkAll134_Click")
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

Private Function Validate_date_Preview() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strDateFrom As String
Dim strDateTo As String
Dim strEN_ID_fr As String
Dim strEN_ID_To As String
Dim strOrgdesc As String
Dim strXX As String
   Validate_date_Preview = False
   'Debug.Print "Validate_date_Preview", treeReport.SelectedItem.Text
   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
      
      
      
      Case "EMSF104"
      
         
         If txtBudgetYr(2).Text <> "" Then
            If val(txtBudgetYr(2).Text) > gUser.Default_Budget_Year Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblyear.Caption, " [ต้องไม่มากกว่าปีงบประมาณปัจจุบัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtBudgetYr(2).SetFocus
               GoTo BEFORE_EXIT
            Else
               If Not Validate_Year(txtBudgetYr(2).Text) Then
                  If txtBudgetYr(2).enabled Then txtBudgetYr(2).SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYr(2).enabled Then txtBudgetYr(2).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         mOrgcodeF104_fr = "": mOrgcodeF104_to = ""

         If mskOrgid104(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid104(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid104(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid104(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid104(0).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc104(0).Text = strOrgdesc
         End If
         
         If mskOrgid104(1) = gConstOrgFormat And mskOrgid104(0) <> gConstOrgFormat Then
            mskOrgid104(1).Text = mskOrgid104(0).Text
            If Not Validate_Org(mskOrgid104(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid104(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid104(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid104(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc104(1).Text = strOrgdesc
         ElseIf mskOrgid104(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid104(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid104(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid104(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid104(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc104(1).Text = strOrgdesc
         End If
         
         If Not CheckOrgFromTo(mskOrgid104(0).Text, mskOrgid104(1).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึง)") Then
            mLock.UnlockUI
            If mskOrgid104(0).enabled Then mskOrgid104(0).SetFocus
            GoTo BEFORE_EXIT
         End If

         
      Case "EMSR101"
         
         If mskDoh_id = gConstMachineFormat8 Then
            Call GetResMsg(0, GetMsg(Missing_Data, Label14.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDoh_id.enabled Then mskDoh_id.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not Validate_MskMachine(mskDoh_id, , "รหัสหมายเลขเครื่องจักร") Then mLock.UnlockUI: mskDoh_id.SetFocus: GoTo BEFORE_EXIT
            If Not Get_DohID(mskDoh_id, mDoh_ID, "รหัสหมายเลขเครื่องจักร") Then mLock.UnlockUI: mskDoh_id.SetFocus: GoTo BEFORE_EXIT
         End If
      
      Case "EMSR102"
          
''         If gCurrBudgetEquipType <> "F" Then
'            Call GetResMsg(0, GetMsg(Invalid_Data, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            GoTo BEFORE_EXIT
'         End If
         
         If txtBudgetYr(3).Text <> "" Then
            If val(txtBudgetYr(3).Text) > Format(GetServerUserDate, "YYYY") Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblyear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtBudgetYr(3).SetFocus
               GoTo BEFORE_EXIT
            Else
               If Not Validate_Year(txtBudgetYr(3).Text) Then
                  If txtBudgetYr(3).enabled Then txtBudgetYr(3).SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYr(3).enabled Then txtBudgetYr(3).SetFocus
            GoTo BEFORE_EXIT
         End If
         If txtEN_idfrom(0).Text <> "" Then
            If Len(txtEN_idfrom(0).Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idfrom(0).enabled Then txtEN_idfrom(0).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEN_idfrom(0).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblEN_id.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idfrom(0).enabled Then txtEN_idfrom(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If txtEN_idto(0).Text <> "" Then
            If Len(txtEN_idto(0).Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idto(0).enabled Then txtEN_idto(0).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEN_idto(0).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblEN_id.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idto(0).enabled Then txtEN_idto(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         strEN_ID_fr = txtEN_idfrom(0).Text
         strEN_ID_To = txtEN_idto(0).Text
         If strEN_ID_fr <> "" And strEN_ID_To = "" Then
            txtEN_idto(0).Text = txtEN_idfrom(0).Text
            strEN_ID_To = strEN_ID_fr
         ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_idfrom(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(strEN_ID_To) < val(strEN_ID_fr) Then
            'Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_idto(0).SetFocus
            GoTo BEFORE_EXIT
         End If
               
      
      Case "EMSR103"
      
'         If gCurrBudgetEquipType <> "F" Then
'            Call GetResMsg(0, GetMsg(Invalid_Data, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            GoTo BEFORE_EXIT
'         End If

         If txtBudgetYearR103.Text <> "" Then
            If val(txtBudgetYearR103.Text) > Format(GetServerUserDate, "YYYY") Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblyear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtBudgetYearR103.SetFocus
               GoTo BEFORE_EXIT
            Else
               If Not Validate_Year(txtBudgetYearR103.Text) Then
                  If txtBudgetYearR103.enabled Then txtBudgetYearR103.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYearR103.enabled Then txtBudgetYearR103.SetFocus
            GoTo BEFORE_EXIT
         End If
         
      
      Case "EMSR105"
      
         If txtBudgetYr(1).Text <> "" Then
            If val(txtBudgetYr(1).Text) > gUser.Default_Budget_Year Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblyear.Caption, " [ต้องไม่มากกว่าปีงบประมาณปัจจุบัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtBudgetYr(1).SetFocus
               GoTo BEFORE_EXIT
            Else
               If Not Validate_Year(txtBudgetYr(1).Text) Then
                  If txtBudgetYr(1).enabled Then txtBudgetYr(1).SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYr(1).enabled Then txtBudgetYr(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If txtOrg_Desc(2).Text = "" Then
            If mskOrgid(2) <> gConstOrgFormat Then
               If Not Validate_Org(mskOrgid(2), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(2).SetFocus: GoTo BEFORE_EXIT
               If Not Get_Org(mskOrgid(2), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(2).SetFocus: GoTo BEFORE_EXIT
               txtOrg_Desc(2).Text = strOrgdesc
            Else
               Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If mskOrgid(2).enabled Then mskOrgid(2).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If mskOrgid(1) = gConstOrgFormat Then
            mskOrgid(1).Text = mskOrgid(2).Text
            If Not Validate_Org(mskOrgid(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc(1).Text = strOrgdesc
         Else
            If Not Validate_Org(mskOrgid(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc(1).Text = strOrgdesc
         End If

         
         If Not CheckOrgFromTo(mskOrgid(2).Text, mskOrgid(1).Text, "ศูนย์เครื่องจักรกลต้นสังกัด", "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then
            mLock.UnlockUI
            mskOrgid(2).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If txtEN_idfrom(1).Text <> "" Then
            If Len(txtEN_idfrom(1).Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idfrom(1).enabled Then txtEN_idfrom(1).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEN_idfrom(1).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idfrom(1).enabled Then txtEN_idfrom(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If txtEN_idto(1).Text <> "" Then
            If Len(txtEN_idto(1).Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idto(1).enabled Then txtEN_idto(1).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEN_idto(1).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idto(1).enabled Then txtEN_idto(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         strEN_ID_fr = txtEN_idfrom(1).Text
         strEN_ID_To = txtEN_idto(1).Text
         If strEN_ID_fr <> "" And strEN_ID_To = "" Then
            txtEN_idto(1).Text = txtEN_idfrom(1).Text
            strEN_ID_To = strEN_ID_fr
         ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_idfrom(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(strEN_ID_To) < val(strEN_ID_fr) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_idto(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If cboEcoLife105.listindex = -1 Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblEcoLife105.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboEcoLife105.SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "EMSR106"
      
         If txtEN_idfrom(2).Text <> "" Then
            If Len(txtEN_idfrom(2).Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idfrom(2).enabled Then txtEN_idfrom(2).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEN_idfrom(2).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idfrom(2).enabled Then txtEN_idfrom(2).SetFocus
               GoTo BEFORE_EXIT
            End If
         
         End If
         If txtEN_idto(2).Text <> "" Then
            If Len(txtEN_idto(2).Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idto(2).enabled Then txtEN_idto(2).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEN_idto(2).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idto(2).enabled Then txtEN_idto(2).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         strEN_ID_fr = txtEN_idfrom(2).Text
         strEN_ID_To = txtEN_idto(2).Text
         If strEN_ID_fr <> "" And strEN_ID_To = "" Then
            txtEN_idto(2).Text = txtEN_idfrom(2).Text
            strEN_ID_To = strEN_ID_fr
         ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_idfrom(2).SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(strEN_ID_To) < val(strEN_ID_fr) Then
            'Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_idto(2).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "EMSR107"
      
         
      
      Case "EMSR108"
         
         If txtOrg_Desc(0).Text = "" Or mOrgId = "" Then
            If mskOrgid(0) <> gConstOrgFormat Then
               If Not Validate_Org(mskOrgid(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(0).SetFocus: GoTo BEFORE_EXIT
               If Not Get_Org(mskOrgid(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(0).SetFocus: GoTo BEFORE_EXIT
               txtOrg_Desc(0).Text = strOrgdesc
            End If
         End If
         
         Dim Flag108 As Boolean
         Dim inx108 As Long
        
         Flag108 = False
         For inx108 = 1 To mCArray_RegisterType.ItemCount
            If mCArray_RegisterType.data(inx108, 0) <> "0" Then
               Flag108 = True
               Exit For
            End If
         Next inx108
         
         If Flag108 = False Then
            Call GetResMsg(0, GetMsg(Missing_Data, Label54.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If chk108.Visible And chk108.enabled Then chk108.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If optUsage11(1).value = True Then
            If val(txtUsage11(1).Text) <= 0 Then
               Call GetResMsg(0, GetMsg(Missing_Data, "อายุการใช้งาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtUsage11(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If optUsage11(2).value = True Then
            If txtUsage11(2).Text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "อายุการใช้งาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtUsage11(2).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
      Case "EMSR109"
         If cboTax_Date(1).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Missing_Data, Label11.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboTax_Date(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         Dim Flag109 As Boolean
         Dim inx109 As Long
        
         Flag109 = False
         For inx109 = 1 To mCArray_RegisterType.ItemCount
            If mCArray_RegisterType.data(inx109, 0) <> "0" Then
               Flag109 = True
               Exit For
            End If
         Next inx109
         
         If Flag109 = False Then
            Call GetResMsg(0, GetMsg(Missing_Data, Label10.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            chk109.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If optUsage11(1).value = True Then
            If Len(txtUsage11(1).Text) > 0 Then
               If val(txtUsage11(1).Text) <= 0 Then
                  Call GetResMsg(0, "ระบุอายุการใช้งานไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtUsage11(1).SetFocus
                  GoTo BEFORE_EXIT
               End If
            Else
               Call GetResMsg(0, GetMsg(Missing_Data, "อายุการใช้งาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtUsage11(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If optUsage11(2).value = True Then
            If txtUsage11(2).Text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "อายุการใช้งาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtUsage11(2).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      
      Case "EMSR110"
      
      Case "EMSR102"
      
      Case "EMSR111"
         
         Dim Flag111 As Boolean
         Dim inx111 As Long
        
         Flag111 = False
         For inx111 = 1 To mCArray_RegisterType.ItemCount
            If mCArray_RegisterType.data(inx111, 0) <> "0" Then
               Flag111 = True
               Exit For
            End If
         Next inx111
         
         If Flag111 = False Then
            Call GetResMsg(0, GetMsg(Missing_Data, Label7.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            chk111.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         
'         mOrgcodeF111_fr = "": mOrgcodeF111_to = ""
'         If mskOrgid111(0) <> gConstOrgFormat Then
'            mOrgcodeF111_fr = Replace(mskOrgid111(0).Text, "-", "")
'            If Not Validate_Org(mskOrgid111(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(0).SetFocus: GoTo BEFORE_EXIT
'            If Not Get_Org(mskOrgid111(0), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(0).SetFocus: GoTo BEFORE_EXIT
'            txtOrg_Desc111(0).Text = strOrgdesc
'         End If
'
'         If mskOrgid111(1) <> gConstOrgFormat Then
'            mOrgcodeF111_to = Replace(mskOrgid111(1).Text, "-", "")
'            If Not Validate_Org(mskOrgid111(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(1).SetFocus: GoTo BEFORE_EXIT
'            If Not Get_Org(mskOrgid111(1), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(1).SetFocus: GoTo BEFORE_EXIT
'            txtOrg_Desc111(1).Text = strOrgdesc
'         End If
'         If mOrgcodeF111_fr <> "" And mOrgcodeF111_to = "" Then
'            mskOrgid111(1).Text = mskOrgid111(0).Text
'            txtOrg_Desc111(1).Text = txtOrg_Desc111(0).Text
'            mOrgcodeF111_to = mOrgcodeF111_fr
'
'         ElseIf mOrgcodeF111_fr <> "" And mOrgcodeF111_to <> "" Then
'            If val(mOrgcodeF111_fr) > val(mOrgcodeF111_to) Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               mLock.UnlockUI
'               mskOrgid111(1).SetFocus
'               GoTo BEFORE_EXIT
'            End If
'         ElseIf mOrgcodeF111_fr = "" And mOrgcodeF111_to <> "" Then
'            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            If mskOrgid111(0).enabled Then mskOrgid111(0).SetFocus
'            GoTo BEFORE_EXIT
'         End If
         If mskOrgid111(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid111(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid111(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(0).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc111(0).Text = strOrgdesc
         End If
         
         If mskOrgid111(1) = gConstOrgFormat And mskOrgid111(0) <> gConstOrgFormat Then
            mskOrgid111(1).Text = mskOrgid111(0).Text
            If Not Validate_Org(mskOrgid111(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid111(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid111(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc111(1).Text = strOrgdesc
         ElseIf mskOrgid111(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid111(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid111(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid111(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid111(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc111(1).Text = strOrgdesc
         End If
         
         If Not CheckOrgFromTo(mskOrgid111(0).Text, mskOrgid111(1).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึง)") Then
            mLock.UnlockUI
            If mskOrgid111(0).enabled Then mskOrgid111(0).SetFocus
            GoTo BEFORE_EXIT
         End If

         
         If optUsage11(1).value = True Then
            If Len(txtUsage11(1).Text) > 0 Then
               If val(txtUsage11(1).Text) <= 0 Then
                  Call GetResMsg(0, "ระบุอายุการใช้งานไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtUsage11(1).SetFocus
                  GoTo BEFORE_EXIT
               End If
            Else
               Call GetResMsg(0, GetMsg(Missing_Data, "อายุการใช้งาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtUsage11(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If optUsage11(2).value = True Then
            If txtUsage11(2).Text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "อายุการใช้งาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtUsage11(2).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
      Case "EMSR112"
      
      Case "EMSR113"
      
         If txtOrg_Desc(0).Text = "" Or mOrgId = "" Then
            If mskOrgid(0) <> gConstOrgFormat Then
               If Not Validate_Org(mskOrgid(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(0).SetFocus: GoTo BEFORE_EXIT
               If Not Get_Org(mskOrgid(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(0).SetFocus: GoTo BEFORE_EXIT
               txtOrg_Desc(0).Text = strOrgdesc
            End If
         End If
         
      Case "EMSR114"
      
      Case "EMSR115"
      
         If txtOrg_Desc(0).Text = "" Or mOrgId = "" Then
            If mskOrgid(0) <> gConstOrgFormat Then
               If Not Validate_Org(mskOrgid(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(0).SetFocus: GoTo BEFORE_EXIT
               If Not Get_Org(mskOrgid(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(0).SetFocus: GoTo BEFORE_EXIT
               txtOrg_Desc(0).Text = strOrgdesc
            End If
         End If
      
      Case "EMSR116"
      
         If cboTax_Date(0).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "งวดภาษี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboTax_Date(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         If txtOrg_Desc(3).Text = "" Or mOrgId = "" Then
            If mskOrgid(3) <> gConstOrgFormat Then
               If Not Validate_Org(mskOrgid(3), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(3).SetFocus: GoTo BEFORE_EXIT
               If Not Get_Org(mskOrgid(3), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(3).SetFocus: GoTo BEFORE_EXIT
               txtOrg_Desc(3).Text = strOrgdesc
            End If
         End If
         
      Case "EMSR117"
      
         If txtBudgetYr1.Text <> "" Then
            If val(txtBudgetYr1.Text) > Format(GetServerUserDate, "YYYY") Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblYear1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtBudgetYr1.SetFocus
               GoTo BEFORE_EXIT
            Else
               If Not Validate_Year(txtBudgetYr1.Text) Then
                  If txtBudgetYr1.enabled Then txtBudgetYr1.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblYear1.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYr1.enabled Then txtBudgetYr1.SetFocus
            GoTo BEFORE_EXIT
         End If
           
         If mskOrgCode117(0) = gConstOrgFormat Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskOrgCode117(0).SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not Validate_Org(mskOrgCode117(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode117(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgCode117(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode117(0).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc117(0).Text = strOrgdesc
         End If
         
         If mskOrgCode117(1) = gConstOrgFormat Then
            mskOrgCode117(1).Text = mskOrgCode117(0).Text
            If Not Validate_Org(mskOrgCode117(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode117(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgCode117(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgCode117(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc117(1).Text = strOrgdesc
         Else
            If Not Validate_Org(mskOrgCode117(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode117(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgCode117(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgCode117(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc117(1).Text = strOrgdesc
         End If
         
         If Not CheckOrgFromTo(mskOrgCode117(0).Text, mskOrgCode117(1).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึงฉ") Then
            mLock.UnlockUI
            If mskOrgCode117(0).enabled Then mskOrgCode117(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "EMSR118"
      Case "EMSR120"
      Case "EMSR121"
         
         If txtCon_no.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblcon_no.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtCon_no.SetFocus
            GoTo BEFORE_EXIT
         End If
      
      Case "EMSR122"
         
         If txtCon_no.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblcon_no.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtCon_no.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         
      Case "EMSR123"
         If txtBudgetYr123.Text <> "" Then
            If Not Validate_Year(txtBudgetYr123.Text) Then
               mLock.UnlockUI
               If txtBudgetYr123.enabled Then txtBudgetYr123.SetFocus
               GoTo BEFORE_EXIT
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYr123.enabled Then txtBudgetYr123.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If txtEq_Type123(0).Text <> "" Then
            If Not IsNumeric(txtEq_Type123(0).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblEN_id123.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEq_Type123(0).enabled Then txtEq_Type123(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If txtEq_Type123(1).Text <> "" Then
            If Not IsNumeric(txtEq_Type123(1).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, lblEN_id123.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEq_Type123(1).enabled Then txtEq_Type123(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         strEN_ID_fr = txtEq_Type123(0).Text
         strEN_ID_To = txtEq_Type123(1).Text
         If strEN_ID_fr <> "" And strEN_ID_To = "" Then
            txtEq_Type123(1).Text = txtEq_Type123(0).Text
            strEN_ID_To = strEN_ID_fr
         ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEq_Type123(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(strEN_ID_To) < val(strEN_ID_fr) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEq_Type123(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskOrgid123 <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid123, , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid123.SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid123, strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid123.SetFocus: GoTo BEFORE_EXIT
            txtDescOrg123.Text = strOrgdesc
            mOrgId = strXX
         End If
         
      Case "EMSR124"
         
'############################# ปีงบประมาณ #####################################
         If txtYear124.Text <> "" Then
            If Not Validate_Year(txtYear124.Text) Then
               If txtYear124.enabled Then txtYear124.SetFocus
               GoTo BEFORE_EXIT
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtYear124.enabled Then txtYear124.SetFocus
            GoTo BEFORE_EXIT
         End If
         
     
      '############################# หน่วยงาน #####################################
         mOrgcodeF104_fr = "": mOrgcodeF104_to = ""
         If mskOrgid124(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid124(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid124(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid124(0), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid124(0).SetFocus: GoTo BEFORE_EXIT
            txtDescOrg124(0).Text = strOrgdesc
            mOrgcodeF104_fr = mskOrgid124(0).Text
         End If
      
         If mskOrgid124(1).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid124(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid124(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid124(1), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid124(1).SetFocus: GoTo BEFORE_EXIT
            txtDescOrg124(1).Text = strOrgdesc
            mOrgcodeF104_to = mskOrgid124(1).Text
         End If
         If mOrgcodeF104_fr <> "" And mOrgcodeF104_to = "" Then
            mskOrgid124(1).Text = mskOrgid124(0).Text
            txtDescOrg124(1).Text = txtDescOrg124(0).Text
            mOrgcodeF104_to = mOrgcodeF104_fr
         
         ElseIf mOrgcodeF104_fr <> "" And mOrgcodeF104_to <> "" Then
            If val(Replace(mOrgcodeF104_fr, "-", "")) > val(Replace(mOrgcodeF104_to, "-", "")) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               mskOrgid124(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         ElseIf mOrgcodeF104_fr = "" And mOrgcodeF104_to <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrgid124(0).enabled Then mskOrgid124(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      
      Case "EMSR125"
         
         If Trim$(txtBudgetYr125.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYr125.enabled Then txtBudgetYr125.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         
         If Not IsNumeric(Trim$(txtBudgetYr125.Text)) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYr125.enabled Then txtBudgetYr125.SetFocus
            GoTo BEFORE_EXIT
         End If
      Case "EMSR126"
      
      '############################# ปีงบประมาณ #####################################
         If txtYear126.Text <> "" Then
            'If val(txtYear126.Text) > Format(GetServerUserDate, "YYYY") Then
            '   Call GetResMsg(0, GetMsg(Invalid_Data, lblyear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            '   mLock.UnlockUI
            '   txtYear126.SetFocus
            '   GoTo BEFORE_EXIT
            'Else
               If Not Validate_Year(txtYear126.Text) Then
                  If txtYear126.enabled Then txtYear126.SetFocus
                  GoTo BEFORE_EXIT
               End If
           ' End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtYear126.enabled Then txtYear126.SetFocus
            GoTo BEFORE_EXIT
         End If
         
     '############################# ดัชนีสภาพ #####################################
       If OptType126(0).value Then
       
         
               If txtEq_ind126(0).Text <> "" Then
                  If Len(txtEq_ind126(0).Text) <> 1 Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสภาพดัชนีเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If txtEq_ind126(0).enabled Then txtEq_ind126(0).SetFocus
                     GoTo BEFORE_EXIT
                  End If
                  If Not IsNumeric(txtEq_ind126(0).Text) Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสภาพดัชนีเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If txtEq_ind126(0).enabled Then txtEq_ind126(0).SetFocus
                     GoTo BEFORE_EXIT
                  End If
               End If
               If txtEq_ind126(1).Text <> "" Then
                  If Len(txtEq_ind126(1).Text) <> 1 Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสภาพดัชนีเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If txtEq_ind126(1).enabled Then txtEq_ind126(1).SetFocus
                     GoTo BEFORE_EXIT
                  End If
                  If Not IsNumeric(txtEq_ind126(1).Text) Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสภาพดัชนีเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If txtEq_ind126(1).enabled Then txtEq_ind126(1).SetFocus
                     GoTo BEFORE_EXIT
                  End If
               End If
               strEN_ID_fr = Trim$(txtEq_ind126(0).Text)
               strEN_ID_To = Trim$(txtEq_ind126(1).Text)
               If strEN_ID_fr <> "" And strEN_ID_To = "" Then
                  txtEq_ind126(1).Text = txtEq_ind126(0).Text
                  strEN_ID_To = strEN_ID_fr
               ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "รหัสสภาพดัชนี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtEq_ind126(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
               If val(strEN_ID_To) < val(strEN_ID_fr) Then
                  Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสภาพดัชนี", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtEq_ind126(1).SetFocus
                  GoTo BEFORE_EXIT
               End If
       Else
       
               If txtEq_ind126(0).Text <> "" Then
                  If Len(txtEq_ind126(0).Text) <> 1 Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "สถานะเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If txtEq_ind126(0).enabled Then txtEq_ind126(0).SetFocus
                     GoTo BEFORE_EXIT
                  End If
                  If Trim$(txtEq_ind126(0).Text) <> "A" And Trim$(txtEq_ind126(0).Text) <> "B" And Trim$(txtEq_ind126(0).Text) <> "C" And _
                     Trim$(txtEq_ind126(0).Text) <> "D" And Trim$(txtEq_ind126(0).Text) <> "E" And Trim$(txtEq_ind126(0).Text) <> "F" Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "สถานะเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If txtEq_ind126(0).enabled Then txtEq_ind126(0).SetFocus
                     GoTo BEFORE_EXIT
                  End If
               End If
               If txtEq_ind126(1).Text <> "" Then
                  If Len(txtEq_ind126(1).Text) <> 1 Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "สถานะเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If txtEq_ind126(1).enabled Then txtEq_ind126(1).SetFocus
                     GoTo BEFORE_EXIT
                  End If
                  If Trim$(txtEq_ind126(1).Text) <> "A" And Trim$(txtEq_ind126(1).Text) <> "B" And Trim$(txtEq_ind126(1).Text) <> "C" And _
                     Trim$(txtEq_ind126(1).Text) <> "D" And Trim$(txtEq_ind126(1).Text) <> "E" And Trim$(txtEq_ind126(1).Text) <> "F" Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "สถานะเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     If txtEq_ind126(1).enabled Then txtEq_ind126(1).SetFocus
                     GoTo BEFORE_EXIT
                  End If
               End If
               strEN_ID_fr = Trim$(txtEq_ind126(0).Text)
               strEN_ID_To = Trim$(txtEq_ind126(1).Text)
               If strEN_ID_fr <> "" And strEN_ID_To = "" Then
                  txtEq_ind126(1).Text = txtEq_ind126(0).Text
                  strEN_ID_To = strEN_ID_fr
               ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "สถานะเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtEq_ind126(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
               If Trim$(strEN_ID_To) < Trim$(strEN_ID_fr) Then
                  Call GetResMsg(0, GetMsg(Invalid_Data, "สถานะเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtEq_ind126(1).SetFocus
                  GoTo BEFORE_EXIT
               End If
       
       
       End If
         
      '############################# รหัสเครื่องจักร #####################################
         
         If txtEq_Type126(0).Text <> "" Then
            If Len(txtEq_Type126(0).Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEq_Type126(0).enabled Then txtEq_Type126(0).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEq_Type126(0).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEq_Type126(0).enabled Then txtEq_Type126(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If txtEq_Type126(1).Text <> "" Then
            If Len(txtEq_Type126(1).Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEq_Type126(1).enabled Then txtEq_Type126(1).SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEq_Type126(1).Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEq_Type126(1).enabled Then txtEq_Type126(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         strEN_ID_fr = Trim$(txtEq_Type126(0).Text)
         strEN_ID_To = Trim$(txtEq_Type126(1).Text)
         If strEN_ID_fr <> "" And strEN_ID_To = "" Then
            txtEq_Type126(1).Text = txtEq_Type126(0).Text
            strEN_ID_To = strEN_ID_fr
         ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEq_Type126(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(strEN_ID_To) < val(strEN_ID_fr) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEq_Type126(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      '############################# ศูนย์เครื่องจักรกลต้นสังกัด #####################################
         mOrgcodeF104_fr = "": mOrgcodeF104_to = ""
         If mskOrgid126(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid126(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid126(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid126(0), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid126(0).SetFocus: GoTo BEFORE_EXIT
            txtDescOrg126(0).Text = strOrgdesc
            mOrgcodeF104_fr = mskOrgid126(0).Text
         End If
      
         If mskOrgid126(1).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid126(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid126(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid126(1), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid126(1).SetFocus: GoTo BEFORE_EXIT
            txtDescOrg126(1).Text = strOrgdesc
            mOrgcodeF104_to = mskOrgid126(1).Text
         End If
         If mOrgcodeF104_fr <> "" And mOrgcodeF104_to = "" Then
            mskOrgid126(1).Text = mskOrgid126(0).Text
            txtDescOrg126(1).Text = txtDescOrg126(0).Text
            mOrgcodeF104_to = mOrgcodeF104_fr
         
         ElseIf mOrgcodeF104_fr <> "" And mOrgcodeF104_to <> "" Then
            If val(Replace(mOrgcodeF104_fr, "-", "")) > val(Replace(mOrgcodeF104_to, "-", "")) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               mskOrgid126(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         ElseIf mOrgcodeF104_fr = "" And mOrgcodeF104_to <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrgid126(0).enabled Then mskOrgid126(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "EMSR127"
         If txtBudgetYr_new.Text <> "" Then
            If val(txtBudgetYr_new.Text) > gUser.Default_Budget_Year Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [ต้องไม่มากกว่าปีงบประมาณปัจจุบัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtBudgetYr_new.SetFocus
               GoTo BEFORE_EXIT
            Else
               If Not Validate_Year(txtBudgetYr_new.Text) Then
                  If txtBudgetYr_new.enabled Then txtBudgetYr_new.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYr_new.enabled Then txtBudgetYr_new.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If cboMonth(0).listindex < 0 Then
            MsgBox GetMsg(Require_Data_Combo, "เดือน", "", vbExclamation), vbExclamation
            mLock.UnlockUI
            If cboMonth(0).enabled Then cboMonth(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If txtOrg_Desc(4).Text = "" Or mOrgId = "" Then
            If mskOrgid(4) <> gConstOrgFormat Then
               If Not Validate_Org(mskOrgid(4), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(2).SetFocus: GoTo BEFORE_EXIT
               If Not Get_Org(mskOrgid(4), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid(2).SetFocus: GoTo BEFORE_EXIT
               txtOrg_Desc(4).Text = strOrgdesc
            End If
         End If
         
         If txtEN_idfrom_new.Text <> "" Then
            If Len(txtEN_idfrom_new.Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idfrom_new.enabled Then txtEN_idfrom_new.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEN_idfrom_new.Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มต้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idfrom_new.enabled Then txtEN_idfrom_new.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If txtEN_idto_new.Text <> "" Then
            If Len(txtEN_idto_new.Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idto_new.enabled Then txtEN_idto_new.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEN_idto_new.Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEN_idto_new.enabled Then txtEN_idto_new.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         strEN_ID_fr = txtEN_idfrom_new.Text
         strEN_ID_To = txtEN_idto_new.Text
         If strEN_ID_fr <> "" And strEN_ID_To = "" Then
            txtEN_idto_new.Text = txtEN_idfrom_new.Text
            strEN_ID_To = strEN_ID_fr
         ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_idfrom_new.SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(strEN_ID_To) < val(strEN_ID_fr) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_idto_new.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not validate_cboBudgetEquipType(cboBudgetEquipType127, True) Then
            mLock.UnlockUI
            cboBudgetEquipType127.SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "EMSR128"
         If txtEqTypeCode20_From.Text <> "" Then
            If Len(txtEqTypeCode20_From.Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEqTypeCode20_From.enabled Then txtEqTypeCode20_From.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEqTypeCode20_From.Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEqTypeCode20_From.enabled Then txtEqTypeCode20_From.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If txtEqTypeCode20_To.Text <> "" Then
            If Len(txtEqTypeCode20_To.Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEqTypeCode20_To.enabled Then txtEqTypeCode20_To.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEqTypeCode20_To.Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEqTypeCode20_To.enabled Then txtEqTypeCode20_To.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         strEN_ID_fr = txtEqTypeCode20_From.Text
         strEN_ID_To = txtEqTypeCode20_To.Text
         If strEN_ID_fr <> "" And strEN_ID_To = "" Then
            txtEqTypeCode20_To.Text = txtEqTypeCode20_From.Text
            strEN_ID_To = strEN_ID_fr
         ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEqTypeCode20_From.SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(strEN_ID_To) < val(strEN_ID_fr) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEqTypeCode20_From.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not validate_cboBudgetEquipType(cboBudgetEquipType128, True) Then
            mLock.UnlockUI
            cboBudgetEquipType128.SetFocus
            GoTo BEFORE_EXIT
         End If
      
      Case "EMSR129"
         '############################# ศูนย์เครื่องจักรกลต้นสังกัด #####################################

         If mskOrgid129(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid129(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid129(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid129(0), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid129(0).SetFocus: GoTo BEFORE_EXIT
            txtDescOrg129(0).Text = strOrgdesc
         End If
         If mskOrgid129(1).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid129(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid129(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid129(1), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid129(1).SetFocus: GoTo BEFORE_EXIT
            txtDescOrg129(1).Text = strOrgdesc
         End If
         
         If mskOrgid129(0) <> gConstOrgFormat And mskOrgid129(1).Text = gConstOrgFormat Then
            mskOrgid129(1).Text = mskOrgid129(0).Text
            txtDescOrg129(1).Text = txtDescOrg129(0).Text
         ElseIf mskOrgid129(0) <> gConstOrgFormat And mskOrgid129(1).Text <> gConstOrgFormat Then
            If val(Replace(mskOrgid129(0), "-", "")) > val(Replace(mskOrgid129(1), "-", "")) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               mskOrgid129(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         ElseIf mskOrgid129(0).Text = "" And mskOrgid129(1).Text <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrgid129(0).enabled Then mskOrgid129(0).SetFocus
            GoTo BEFORE_EXIT
         End If
   
         If Not validate_cboBudgetEquipType(cboBudgetEquipType129, True) Then
            mLock.UnlockUI
            cboBudgetEquipType129.SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "EMSR130"
      
         '############################# ปีงบประมาณ #####################################
         If txtYear130.Text <> "" Then
            If Not Validate_Year(txtYear130.Text) Then
               If txtYear130.enabled Then txtYear130.SetFocus
               GoTo BEFORE_EXIT
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblYear130.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtYear130.enabled Then txtYear130.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         '############################# ศูนย์เครื่องจักรกลต้นสังกัด #####################################
         
        mOrgcodeF104_fr = "": mOrgcodeF104_to = ""
         If mskOrgid130(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid130(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid130(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid130(0), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid130(0).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc130(0).Text = strOrgdesc
            mOrgcodeF104_fr = Format_Org(mskOrgid130(0).Text, False)
         End If
      
         If mskOrgid130(1) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid130(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid130(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid130(1), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid130(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc130(1).Text = strOrgdesc
            mOrgcodeF104_to = Format_Org(mskOrgid130(1).Text, False)
         End If
         If mOrgcodeF104_fr <> "" And mOrgcodeF104_to = "" Then
            mskOrgid130(1).Text = mskOrgid130(0).Text
            txtOrg_Desc130(1).Text = txtOrg_Desc130(0).Text
            mOrgcodeF104_to = mOrgcodeF104_fr
         
         ElseIf mOrgcodeF104_fr <> "" And mOrgcodeF104_to <> "" Then
            If val(mOrgcodeF104_fr) > val(mOrgcodeF104_to) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               mskOrgid130(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         ElseIf mOrgcodeF104_fr = "" And mOrgcodeF104_to <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrgid130(0).enabled Then mskOrgid130(0).SetFocus
            GoTo BEFORE_EXIT
         End If
          
         '############################# วันที่ตรวจรับ #####################################
          
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text = gConstMskDate Then
            mskDate(1).Text = mskDate(0).Text
         ElseIf mskDate(0).Text = gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ตรวจรับ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDate(0).enabled Then mskDate(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่ตรวจรับ", "ถึง", False) Then
            mLock.UnlockUI
            mskDate(0).SetFocus
            GoTo BEFORE_EXIT
         End If
                   
      Case "EMSR131"
         
          '############################# ศูนย์เครื่องจักรกลต้นสังกัด #####################################
         
'        mOrgcodeF104_fr = "": mOrgcodeF104_to = ""
'         If mskOrgid131(0).Text = gConstOrgFormat Then
'            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            If mskOrgid131(0).enabled Then mskOrgid131(0).SetFocus
'            GoTo BEFORE_EXIT
'         End If
'
'         If mskOrgid131(1).Text = gConstOrgFormat Then
'            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            If mskOrgid131(1).enabled Then mskOrgid131(1).SetFocus
'            GoTo BEFORE_EXIT
'         End If
'
'         If mskOrgid131(0) <> gConstOrgFormat Then
'            mOrgcodeF104_fr = Replace(mskOrgid131(0).Text, "-", "")
'            If Not Validate_Org(mskOrgid131(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(0).SetFocus: GoTo BEFORE_EXIT
'            If Not Get_Org(mskOrgid131(0), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(0).SetFocus: GoTo BEFORE_EXIT
'            txtOrg_Desc131(0).Text = strOrgdesc
'         End If
'
'         If mskOrgid131(1) <> gConstOrgFormat Then
'            mOrgcodeF104_to = Replace(mskOrgid131(1).Text, "-", "")
'            If Not Validate_Org(mskOrgid131(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(1).SetFocus: GoTo BEFORE_EXIT
'            If Not Get_Org(mskOrgid131(1), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(1).SetFocus: GoTo BEFORE_EXIT
'            txtOrg_Desc131(1).Text = strOrgdesc
'         End If
'         If mOrgcodeF104_fr <> "" And mOrgcodeF104_to = "" Then
'            mskOrgid131(1).Text = mskOrgid131(0).Text
'            txtOrg_Desc131(1).Text = txtOrg_Desc131(0).Text
'            mOrgcodeF104_to = mOrgcodeF104_fr
'
'         ElseIf mOrgcodeF104_fr <> "" And mOrgcodeF104_to <> "" Then
'            If val(mOrgcodeF104_fr) > val(mOrgcodeF104_to) Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               mLock.UnlockUI
'               mskOrgid131(1).SetFocus
'               GoTo BEFORE_EXIT
'            End If
'         ElseIf mOrgcodeF104_fr = "" And mOrgcodeF104_to <> "" Then
'            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            If mskOrgid131(0).enabled Then mskOrgid131(0).SetFocus
'            GoTo BEFORE_EXIT
'         End If

         If mskOrgid131(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid131(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid131(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(0).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc131(0).Text = strOrgdesc
         Else
            MsgBox GetMsg(Missing_Data, "ศูนย์ฯต้นสังกัด"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If mskOrgid131(0).Visible And mskOrgid131(0).enabled Then
               mskOrgid131(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If mskOrgid131(1) = gConstOrgFormat And mskOrgid131(0) <> gConstOrgFormat Then
            mskOrgid131(1).Text = mskOrgid131(0).Text
            If Not Validate_Org(mskOrgid131(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid131(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid131(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc131(1).Text = strOrgdesc
         ElseIf mskOrgid131(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid131(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid131(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid131(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid131(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc131(1).Text = strOrgdesc
         End If
         
         If Not CheckOrgFromTo(mskOrgid131(0).Text, mskOrgid131(1).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึง)") Then
            mLock.UnlockUI
            If mskOrgid131(0).enabled Then mskOrgid131(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         

         
         '############################# รหัสเครื่องจักรกล #####################################
         
         strEN_ID_fr = txtEN_From.Text
         strEN_ID_To = txtEN_To.Text
         If strEN_ID_fr <> "" And strEN_ID_To = "" Then
            txtEN_To.Text = txtEN_From.Text
            strEN_ID_To = strEN_ID_fr
         ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_From.SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(strEN_ID_To) < val(strEN_ID_fr) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEN_To.SetFocus
            GoTo BEFORE_EXIT
         End If
         
        '############################# วันที่คุ้มครอง #####################################
          
         If mskDate(2).Text <> gConstMskDate And mskDate(3).Text = gConstMskDate Then
            mskDate(3).Text = mskDate(2).Text
         ElseIf mskDate(2).Text = gConstMskDate And mskDate(3).Text <> gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่คุ้มครอง", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDate(2).enabled Then mskDate(2).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateDateFromTo(mskDate(2).Text, mskDate(3).Text, "วันที่คุ้มครอง", "ถึง", False) Then
            mLock.UnlockUI
            mskDate(2).SetFocus
            GoTo BEFORE_EXIT
         End If
          
'         If Not Validate_Date_MaskEd(mskDate(2), "วันที่คุ้มครองเริ่มต้น", False) Then GoTo BEFORE_EXIT
'         If Not Validate_Date_MaskEd(mskDate(3), "วันที่คุ้มครองสิ้นสุด", False) Then GoTo BEFORE_EXIT
'
     Case "EMSR132"
         If Trim$(txtBudgetYear132.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear132.enabled Then txtBudgetYear132.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If cboMonth132_end.listindex <> -1 Then
            If cboMonth132_start.listindex > cboMonth132_end.listindex Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "เดือน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cboMonth132_start.enabled Then cboMonth132_start.SetFocus
               GoTo BEFORE_EXIT
         End If
         End If
         
         If mskOrgCode132(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgCode132(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode132(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgCode132(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode132(0).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc132(0).Text = strOrgdesc
         End If
         
         If mskOrgCode132(1) = gConstOrgFormat And mskOrgCode132(0) <> gConstOrgFormat Then
            mskOrgCode132(1).Text = mskOrgCode132(0).Text
            If Not Validate_Org(mskOrgCode132(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode132(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgCode132(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgCode132(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc132(1).Text = strOrgdesc
         ElseIf mskOrgCode132(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgCode132(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode132(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgCode132(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgCode132(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc132(1).Text = strOrgdesc
         End If
         
         If Not CheckOrgFromTo(mskOrgCode132(0).Text, mskOrgCode132(1).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึง)") Then
            mLock.UnlockUI
            If mskOrgCode132(0).enabled Then mskOrgCode132(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "EMSR133"
            
         '############################# ศูนย์เครื่องจักรกลต้นสังกัด #####################################
         
'        mOrgcodeF104_fr = "": mOrgcodeF104_to = ""
'         If mskOrgid133(0) <> gConstOrgFormat Then
'            mOrgcodeF104_fr = Replace(mskOrgid133(0).Text, "-", "")
'            If Not Validate_Org(mskOrgid133(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(0).SetFocus: GoTo BEFORE_EXIT
'            If Not Get_Org(mskOrgid133(0), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(0).SetFocus: GoTo BEFORE_EXIT
'            txtOrg_Desc133(0).Text = strOrgdesc
'         End If
'
'         If mskOrgid133(1) <> gConstOrgFormat Then
'            mOrgcodeF104_to = Replace(mskOrgid133(1).Text, "-", "")
'            If Not Validate_Org(mskOrgid133(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(1).SetFocus: GoTo BEFORE_EXIT
'            If Not Get_Org(mskOrgid133(1), strOrgdesc, strXX, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(1).SetFocus: GoTo BEFORE_EXIT
'            txtOrg_Desc133(1).Text = strOrgdesc
'         End If
'         If mOrgcodeF104_fr <> "" And mOrgcodeF104_to = "" Then
'            mskOrgid133(1).Text = mskOrgid133(0).Text
'            txtOrg_Desc133(1).Text = txtOrg_Desc133(0).Text
'            mOrgcodeF104_to = mOrgcodeF104_fr
'
'         ElseIf mOrgcodeF104_fr <> "" And mOrgcodeF104_to <> "" Then
'            If val(mOrgcodeF104_fr) > val(mOrgcodeF104_to) Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               mLock.UnlockUI
'               mskOrgid133(1).SetFocus
'               GoTo BEFORE_EXIT
'            End If
'         ElseIf mOrgcodeF104_fr = "" And mOrgcodeF104_to <> "" Then
'            Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลต้นสังกัด", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            If mskOrgid133(0).enabled Then mskOrgid133(0).SetFocus
'            GoTo BEFORE_EXIT
'         End If

         If mskOrgid133(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid133(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid133(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(0).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc133(0).Text = strOrgdesc
         End If
         
         If mskOrgid133(1) = gConstOrgFormat And mskOrgid133(0) <> gConstOrgFormat Then
            mskOrgid133(1).Text = mskOrgid133(0).Text
            If Not Validate_Org(mskOrgid133(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid133(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid133(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc133(1).Text = strOrgdesc
         ElseIf mskOrgid133(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid133(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid133(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid133(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid133(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc133(1).Text = strOrgdesc
         End If
         
         If Not CheckOrgFromTo(mskOrgid133(0).Text, mskOrgid133(1).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึง)") Then
            mLock.UnlockUI
            If mskOrgid133(0).enabled Then mskOrgid133(0).SetFocus
            GoTo BEFORE_EXIT
         End If

         
         '############################# รหัสทะเบียน #####################################
         
         Dim flag As Boolean
         Dim inx As Long
        
         flag = False
         For inx = 1 To mCArray_RegisterType.ItemCount
            If mCArray_RegisterType.data(inx, 0) <> "0" Then
               flag = True
               Exit For
            End If
         Next inx
         
         If flag = False Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblRegType.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            chkAll133.SetFocus
            GoTo BEFORE_EXIT
         End If
         
     Case "EMSR134"
         
         '############################# ศูนย์เครื่องจักรกลต้นสังกัด #####################################

         If mskOrgid134(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid134(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid134(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid134(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid134(0).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc134(0).Text = strOrgdesc
         End If
         
         If mskOrgid134(1) = gConstOrgFormat And mskOrgid134(0) <> gConstOrgFormat Then
            mskOrgid134(1).Text = mskOrgid134(0).Text
            If Not Validate_Org(mskOrgid134(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid134(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid134(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid134(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc134(1).Text = strOrgdesc
         ElseIf mskOrgid134(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid134(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid134(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid134(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid134(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc134(1).Text = strOrgdesc
         End If
         
         If Not CheckOrgFromTo(mskOrgid134(0).Text, mskOrgid134(1).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึง)") Then
            mLock.UnlockUI
            If mskOrgid134(0).enabled Then mskOrgid134(0).SetFocus
            GoTo BEFORE_EXIT
         End If

         
         '############################# รหัสทะเบียน #####################################
         
         Dim Flag134 As Boolean
         Dim inx134 As Long
        
         Flag134 = False
         For inx134 = 1 To mCArray_RegisterType.ItemCount
            If mCArray_RegisterType.data(inx134, 0) <> "0" Then
               Flag134 = True
               Exit For
            End If
         Next inx134
         
         If Flag134 = False Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblRegType134.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            chkAll134.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If cboMonth(1).listindex < 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblMonth134.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboMonth(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If cboMonth(1).listindex > cboMonth(2).listindex And cboMonth(2).listindex <> -1 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblMonth134.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboMonth(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         
         
      Case "EMSR135"
         
         If mskDOH135.Text = gConstMachineFormat8 Or mskDOH135.Text = gConstMachineFormat9 Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblDOH135.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDOH135.enabled Then mskDOH135.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not Validate_MskMachine(mskDOH135, , "รหัสหมายเลขเครื่องจักร") Then mLock.UnlockUI: mskDOH135.SetFocus: GoTo BEFORE_EXIT
            If Not Get_DohID(mskDOH135, mDoh_ID, "รหัสหมายเลขเครื่องจักร") Then mLock.UnlockUI: mskDOH135.SetFocus: GoTo BEFORE_EXIT
         End If
         
      Case "EMSR136"
         
         '############################# ปีงบประมาณ #####################################
         If txtYear136.Text <> "" Then
            If Not Validate_Year(txtYear136.Text) Then
               If txtYear136.enabled Then txtYear136.SetFocus
               GoTo BEFORE_EXIT
            End If
         Else
            Call GetResMsg(0, GetMsg(Missing_Data, lblYear136.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtYear136.enabled Then txtYear136.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         '############################# เดือนที่ส่ง #####################################
         
         If cboMonth(3).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, lblMonth136.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboMonth(3).Visible And cboMonth(3).enabled Then
               cboMonth(3).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboMonth(6).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, lblMonth136.Caption & lblMonth136To.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboMonth(6).Visible And cboMonth(6).enabled Then
               cboMonth(6).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboMonth(6).listindex < cboMonth(3).listindex Then
            Call GetResMsg(0, lblMonth136.Caption & lblMonth136To.Caption & "น้อยกว่า" & lblMonth136.Caption & " โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboMonth(3).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         '############################# ศูนย์เครื่องจักรกลต้นสังกัด #####################################
         
        mOrgcodeF104_fr = "": mOrgcodeF104_to = ""
         
         If mskOrgid136(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid136(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(0).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid136(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(0).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc136(0).Text = strOrgdesc
         End If
         
         If mskOrgid136(1) = gConstOrgFormat And mskOrgid136(0) <> gConstOrgFormat Then
            mskOrgid136(1).Text = mskOrgid136(0).Text
            If Not Validate_Org(mskOrgid136(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid136(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid136(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc136(1).Text = strOrgdesc
         ElseIf mskOrgid136(0) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid136(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(1).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid136(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid136(1).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc136(1).Text = strOrgdesc
         End If
         
         If Not CheckOrgFromTo(mskOrgid136(0).Text, mskOrgid136(1).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึง)") Then
            mLock.UnlockUI
            If mskOrgid136(0).enabled Then mskOrgid136(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         
         mOrgcodeF136_Receipt_From = "": mOrgcodeF136_Receipt_To = ""


         If mskOrgid136(2) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid136(2), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(2).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid136(2), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(2).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc136(2).Text = strOrgdesc
         End If
         
         If mskOrgid136(3) = gConstOrgFormat And mskOrgid136(2) <> gConstOrgFormat Then
            mskOrgid136(3).Text = mskOrgid136(2).Text
            If Not Validate_Org(mskOrgid136(3), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(3).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid136(3), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid136(3).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc136(3).Text = strOrgdesc
         ElseIf mskOrgid136(2) <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgid136(3), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgid136(3).SetFocus: GoTo BEFORE_EXIT
            If Not Get_Org(mskOrgid136(3), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgid136(3).SetFocus: GoTo BEFORE_EXIT
            txtOrg_Desc136(3).Text = strOrgdesc
         End If
         
         If Not CheckOrgFromTo(mskOrgid136(2).Text, mskOrgid136(3).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึง)") Then
            mLock.UnlockUI
            If mskOrgid136(2).enabled Then mskOrgid136(2).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         
      Case "EMSR137"
         If txtEqTypeCode31_From.Text <> "" Then
            If Len(txtEqTypeCode31_From.Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEqTypeCode31_From.enabled Then txtEqTypeCode31_From.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEqTypeCode31_From.Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEqTypeCode31_From.enabled Then txtEqTypeCode31_From.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If txtEqTypeCode31_To.Text <> "" Then
            If Len(txtEqTypeCode31_To.Text) <> 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEqTypeCode31_To.enabled Then txtEqTypeCode31_To.SetFocus
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(txtEqTypeCode31_To.Text) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรเริ่มสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtEqTypeCode31_To.enabled Then txtEqTypeCode31_To.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         strEN_ID_fr = txtEqTypeCode31_From.Text
         strEN_ID_To = txtEqTypeCode31_To.Text
         If strEN_ID_fr <> "" And strEN_ID_To = "" Then
            txtEqTypeCode31_To.Text = txtEqTypeCode31_From.Text
            strEN_ID_To = strEN_ID_fr
         ElseIf strEN_ID_fr = "" And strEN_ID_To <> "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEqTypeCode31_From.SetFocus
            GoTo BEFORE_EXIT
         End If
         If val(strEN_ID_To) < val(strEN_ID_fr) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักร", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtEqTypeCode31_From.SetFocus
            GoTo BEFORE_EXIT
         End If
         
   Case "EMSR139"
      
         '############################# วันที่จำหน่าย #####################################
         If Not Validate_Date_MaskEd(mskDate(4), "วันที่จำหน่าย", True) Then
            mLock.UnlockUI
            If mskDate(4).enabled Then mskDate(4).SetFocus
            GoTo BEFORE_EXIT
         End If
          
         If Not Validate_Date_MaskEd(mskDate(5), "วันที่จำหน่าย ถึง", False) Then
            mLock.UnlockUI
            If mskDate(5).enabled Then mskDate(5).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not Validate_Date_MaskEd(mskDate(6), "วันที่หยุดใช้", False) Then
            mLock.UnlockUI
            If mskDate(6).enabled Then mskDate(6).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not Validate_Date_MaskEd(mskDate(7), "วันที่หยุดใช้ ถึง", False) Then
            mLock.UnlockUI
            If mskDate(7).enabled Then mskDate(7).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateDateFromTo(mskDate(4).Text, mskDate(5).Text, "วันที่จำหน่าย", "ถึง", False) Then
            mLock.UnlockUI
            mskDate(4).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateDateFromTo(mskDate(6).Text, mskDate(7).Text, "วันที่หยุดใช้", "ถึง", False) Then
            mLock.UnlockUI
            mskDate(6).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(4).Text <> gConstMskDate And mskDate(5).Text = gConstMskDate Then
            mskDate(5).Text = mskDate(4).Text
         ElseIf mskDate(4).Text = gConstMskDate And mskDate(5).Text <> gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จำหน่าย", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDate(4).enabled Then mskDate(4).SetFocus
            GoTo BEFORE_EXIT
         End If

         If mskDate(6).Text <> gConstMskDate And mskDate(7).Text = gConstMskDate Then
            mskDate(7).Text = mskDate(6).Text
         ElseIf mskDate(6).Text = gConstMskDate And mskDate(7).Text <> gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จำหน่าย", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDate(6).enabled Then mskDate(6).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         '############################# วันที่หยุดใช้ #####################################
         
         If cboStopUse.listindex < 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "สถานะ", " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboStopUse.SetFocus
            GoTo BEFORE_EXIT
         End If
       
   Case "EMSR140"
         
         If Not Validate_EMSR140_Preview Then GoTo BEFORE_EXIT
         
   End Select
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_date_Preview = True

   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_date_Preview")
   Err.Raise gErrhandler.LastErrNo, "Validate_date_Preview", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR140_Preview() As Boolean
On Error GoTo ErrHandle
Validate_EMSR140_Preview = False

   If cboTax_Date(2).listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label69.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboTax_Date(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtYear140.Text) <> "" Then
      If Not IsNumeric(Trim$(txtYear140.Text)) Or Len(Trim$(txtYear140.Text)) <> 4 Or val(Trim$(txtYear140.Text)) < 2400 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear140.Caption, " [YYYY ไม่น้อยกว่า 2400]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtYear140.enabled Then txtYear140.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, lblYear140.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear140.enabled Then txtYear140.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   Dim bFlag As Boolean
   Dim nInx As Long
        
   bFlag = False
   For nInx = 1 To mCArray_RegisterType.ItemCount
      If mCArray_RegisterType.data(nInx, 0) <> "0" Then
         bFlag = True
         Exit For
      End If
   Next nInx
         
   If bFlag = False Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label68.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      chk140.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkInsurLaw.value <> checked And chkInsurCls.value <> checked Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblInsurType.Caption, " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      chkInsurLaw.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Dim strOrgdesc As String
   
   If mskOrgCode140(0) <> gConstOrgFormat Then
      If Not Validate_Org(mskOrgCode140(0), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode140(0).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgCode140(0), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode140(0).SetFocus: GoTo BEFORE_EXIT
      txtOrg_Desc140(0).Text = strOrgdesc
   End If
   
   If mskOrgCode140(0) <> gConstOrgFormat And mskOrgCode140(1) = gConstOrgFormat Then
      mskOrgCode140(1).Text = mskOrgCode140(0).Text
      If Not Validate_Org(mskOrgCode140(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode140(1).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgCode140(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgCode140(1).SetFocus: GoTo BEFORE_EXIT
      txtOrg_Desc140(1).Text = strOrgdesc
   ElseIf mskOrgCode140(1) <> gConstOrgFormat Then
      If Not Validate_Org(mskOrgCode140(1), , "ศูนย์เครื่องจักรกลต้นสังกัด") Then mLock.UnlockUI: mskOrgCode140(1).SetFocus: GoTo BEFORE_EXIT
      If Not Get_Org(mskOrgCode140(1), strOrgdesc, mOrgId, "ศูนย์เครื่องจักรกลต้นสังกัด (ถึง)") Then mLock.UnlockUI: mskOrgCode140(1).SetFocus: GoTo BEFORE_EXIT
      txtOrg_Desc140(1).Text = strOrgdesc
   End If
         
   If mskOrgCode140(0) <> gConstOrgFormat And mskOrgCode140(1) <> gConstOrgFormat Then
      If Not CheckOrgFromTo(mskOrgCode140(0).Text, mskOrgCode140(1).Text, "ศูนย์ฯต้นสังกัด", "ศูนย์ฯต้นสังกัด (ถึง)") Then
         mLock.UnlockUI
         If mskOrgCode140(0).enabled Then mskOrgCode140(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
         
    If optUsage11(1).value = True Then
       If Len(txtUsage11(1).Text) > 0 Then
          If val(txtUsage11(1).Text) <= 0 Then
             Call GetResMsg(0, "ระบุอายุการใช้งานไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
             mLock.UnlockUI
             txtUsage11(1).SetFocus
             GoTo BEFORE_EXIT
          End If
       Else
          Call GetResMsg(0, GetMsg(Missing_Data, "อายุการใช้งาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
          mLock.UnlockUI
          txtUsage11(1).SetFocus
          GoTo BEFORE_EXIT
       End If
    End If
    If optUsage11(2).value = True Then
       If txtUsage11(2).Text = "" Then
          Call GetResMsg(0, GetMsg(Missing_Data, "อายุการใช้งาน", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
          mLock.UnlockUI
          txtUsage11(2).SetFocus
          GoTo BEFORE_EXIT
       End If
    End If

Validate_EMSR140_Preview = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR140_Preview")
   Err.Raise gErrhandler.LastErrNo, "Validate_EMSR140_Preview", gErrhandler.LastErrMsg
End Function

Private Function ProcessReport() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim Org_ID As Long
Dim aa As String
Dim LockReasonCode As String
Dim LockReasonName As String
Dim StopUseFlag As String
Dim StartDate As String
Dim EndDate As String
Dim month As String
Dim BudgetEquipType As String
Dim TextBudget As String


   ProcessReport = False
   Load frmPreview
   
   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
'************************  EMSF101  ******************************************
      Case "EMSF101"
      
      
      
'************************  EMSF104  ******************************************
      Case "EMSF104"
         Set rpt = New clsRptEMSF104
         
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(txtBudgetYr(2).Text, "BUDGET_YEAR")
         ' Organize
         
          Call rpt.AddParam(Replace(Replace(mskOrgid104(0).Text, "-", ""), "_", ""), "ORG_CODE_FROM")

          Call rpt.AddParam(Replace(Replace(mskOrgid104(1).Text, "-", ""), "_", ""), "ORG_CODE_TO")
  

'************************  EMSR101  ******************************************
      Case "EMSR101"
      
         Set rpt = New clsRptEMSR101
         
         
         Call rpt.AddParam(mDoh_ID, "DOH_ID")
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
      
'************************  EMSR102  ******************************************
      Case "EMSR102"
      
         'Set rpt = New clsRptEMSR102_2
         Set rpt = New clsRptEMSR102_3
         
         If cboBgType.Text = WORK_FUND_DESC Then
            BudgetEquipType = "F"
         ElseIf cboBgType.Text = WORK_BUDGET_DESC Then
            BudgetEquipType = "B"
         Else
            BudgetEquipType = ""
         End If
         
         Call rpt.AddParam(BudgetEquipType, "BUDGET_EQUIP_TYPE")
         '  ปีงบประมาณ
         Call rpt.AddParam(txtBudgetYr(3).Text, "BUDGET_YEAR")
         
         '   ประเภทเครื่องจักร
         If optIn.value = True Then
            Call rpt.AddParam("Y", "RENT_COND_CODE")   'rent เช่า
         ElseIf optOut.value = True Then
            Call rpt.AddParam("N", "RENT_COND_CODE")   'สนับสนุน
         End If
         
         Call GetIndexOfCboBudgetMonth(cboMonth102, month)
         Call rpt.AddParam(month, "MONTH")

         If cboOrgTask.listindex > -1 Then
            Call rpt.AddParam(mOrgtask(cboOrgTask.listindex, 0), "ORG_TASK_CODE")
            Call rpt.AddParam(mOrgtask(cboOrgTask.listindex, 1), "ORG_TASK_NAME")
         Else
            Call rpt.AddParam("", "ORG_TASK_NAME")
            Call rpt.AddParam("", "ORG_TASK_CODE")
         End If
         
         Call rpt.AddParam("", "ORG_FULLCODE_FROM")
         Call rpt.AddParam("", "ORG_FULLCODE_TO")
         
         '  รหัสเครื่องจักร
         If txtEN_idfrom(0).Text <> "" Then
            Call rpt.AddParam(txtEN_idfrom(0).Text, "EQ_TYPE_CODE_FROM")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_FROM")
         End If
         If txtEN_idto(0).Text <> "" Then
            Call rpt.AddParam(txtEN_idto(0).Text, "EQ_TYPE_CODE_TO")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_TO")
         End If
         
         
         
         
'************************  EMSR103  ******************************************
      Case "EMSR103"
      
         'Set rpt = New clsRptEMSR103_2
         Set rpt = New clsRptEMSR103_3
                    
         'ปีงบประมาณ
         Call rpt.AddParam(txtBudgetYearR103.Text, "BUDGET_YEAR")
         
          'ประเภทเครื่องจักร
         If optIn.value = True Then
            Call rpt.AddParam("Y", "RENT_COND_CODE")     'เช่า
            Call rpt.AddParam(optIn.Caption, "TEXT_RENT")
            Call rpt.AddParam("", "TEXT_SUPPORT")
         ElseIf optOut.value = True Then
            Call rpt.AddParam("N", "RENT_COND_CODE")     'สนับสนุน
            Call rpt.AddParam(optOut.Caption, "TEXT_SUPPORT")
            Call rpt.AddParam("", "TEXT_RENT")
         End If
         
       ' ประเภทเงินเครื่องจักรกล
         If cboBgType.Text = WORK_FUND_DESC Then
            BudgetEquipType = "F"
            TextBudget = WORK_FUND_DESC
         ElseIf cboBgType.Text = WORK_BUDGET_DESC Then
            BudgetEquipType = "B"
            TextBudget = WORK_BUDGET_DESC
         Else
            BudgetEquipType = ""
            TextBudget = WORK_ALL_DESC
         End If
         
         Call rpt.AddParam(BudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(TextBudget, "TEXT_BUDGET")
         
         Call GetIndexOfCboBudgetMonth(cboMonth103, month)
         Call rpt.AddParam(month, "MONTH")
         If cboOrgTask.listindex > -1 Then
            Call rpt.AddParam(mOrgtask(cboOrgTask.listindex, 0), "ORG_TASK_CODE")
            Call rpt.AddParam(mOrgtask(cboOrgTask.listindex, 1), "ORG_TASK_NAME")
         Else
            Call rpt.AddParam("", "ORG_TASK_NAME")
            Call rpt.AddParam("", "ORG_TASK_CODE")
         End If
      
'************************  EMSR105  ******************************************
      Case "EMSR105"
      
         Set rpt = New clsRptEMSR105
         
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(txtBudgetYr(1).Text, "BUDGET_YEAR")
         
         If mOrgId <> "" Then
            Call rpt.AddParam(mOrgId, "ORG_ID")
         Else
            Call rpt.AddParam("", "ORG_ID")
         End If
         
         If txtOrg_Desc(2).Text <> "" Then
            Call rpt.AddParam(Format_Org(mskOrgid(2), False), "ORG_CODE_FROM")
         Else
            Call rpt.AddParam("", "ORG_CODE_FROM")
         End If
         
         If txtOrg_Desc(1).Text <> "" Then
            Call rpt.AddParam(Format_Org(mskOrgid(1), False), "ORG_CODE_TO")
         Else
            Call rpt.AddParam(Format_Org(mskOrgid(2), False), "ORG_CODE_TO")
         End If
         
         
         
        '  รหัสเครื่องจักร
         If txtEN_idfrom(1).Text <> "" Then
            Call rpt.AddParam(txtEN_idfrom(1).Text, "EQ_TYPE_CODE_FROM")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_FROM")
         End If
         If txtEN_idto(1).Text <> "" Then
            Call rpt.AddParam(txtEN_idto(1).Text, "EQ_TYPE_CODE_TO")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_TO")
         End If
         
         
         If cboMonth(4).listindex <> -1 Then
            Call GetIndexOfCboBudgetMonth(cboMonth(4), month)
            Call rpt.AddParam(month, "MONTH_OF_DATE")
            Call rpt.AddParam(cboMonth(4).Text, "MONTH_OF_DATE_NAME")
         Else
            Call rpt.AddParam("", "MONTH_OF_DATE")
            Call rpt.AddParam("", "MONTH_OF_DATE_NAME")
         End If

         If cboMonth(5).listindex <> -1 Then
            Call GetIndexOfCboBudgetMonth(cboMonth(5), month)
            Call rpt.AddParam(month, "MONTH_OF_DATE_TO")
            Call rpt.AddParam(cboMonth(5).Text, "MONTH_OF_DATE_TO_NAME")
         Else
            Call rpt.AddParam("", "MONTH_OF_DATE_TO")
            Call rpt.AddParam("", "MONTH_OF_DATE_TO_NAME")
         End If

         If cboEcoLife105.listindex <> -1 Then
            Call rpt.AddParam(cboEcoLife105.listindex + 1, "SRH_OPTION")
            Call rpt.AddParam(cboEcoLife105.Text, "SRH_OPTION_NAME")
         Else
            Call rpt.AddParam("", "SRH_OPTION")
            Call rpt.AddParam("", "SRH_OPTION_NAME")
         End If

'************************  EMSR106  ******************************************
      Case "EMSR106"
         Set rpt = New clsRptEMSR106
         
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         '  รหัสเครื่องจักร
         If txtEN_idfrom(2).Text <> "" Then
            Call rpt.AddParam(txtEN_idfrom(2).Text, "EQ_TYPE_CODE_FROM")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_FROM")
         End If
         If txtEN_idto(2).Text <> "" Then
            Call rpt.AddParam(txtEN_idto(2).Text, "EQ_TYPE_CODE_TO")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_TO")
         End If
         
         
 '************************  EMSR107 ******************************************
      Case "EMSR107"
         Set rpt = New clsRptEMSR107
         
         '  sort Order
         If cboSort.listindex = 0 Then
            StrService_Opt = "A"
         ElseIf cboSort.listindex = 1 Then
            StrService_Opt = "B"
         End If
         Call rpt.AddParam(StrService_Opt, "SERVICE_OPTION")
         
'************************  EMSR108  ******************************************
      Case "EMSR108"
         Set rpt = New clsRptEMSR108
         Set rpt.CGridArray = mCArray_RegisterType
         
         '  อายุการใช้งาน
         For i = 0 To 2
            If optUsage11(i).value = True Then
               Org_ID = i + 1
               Call rpt.AddParam(Org_ID, "SERVICE_OPTION")
               Exit For
            End If
         Next i
         If txtUsage11(1).Text <> "" Then
            Call rpt.AddParam(txtUsage11(1).Text, "ECO_LIFE_MOF")
         ElseIf txtUsage11(2).Text <> "" Then
            Call rpt.AddParam(txtUsage11(2).Text, "ECO_LIFE_MOF")
         Else
            Call rpt.AddParam("", "ECO_LIFE_MOF")
         End If
         ' Organize
         If mOrgId <> "" Then
            Call rpt.AddParam(mOrgId, "ORG_ID")
         Else
            Call rpt.AddParam("", "ORG_ID")
         End If
            
'************************  EMSR140  ******************************************
      Case "EMSR140"
         
         Set rpt = New clsRptEMSR140
         Set rpt.CGridArray = mCArray_RegisterType
         
          '  เดือน ปี
         Call GetIndexOfCboMonth(cboTax_Date(2), month)
         Call rpt.AddParam(month, "MONTH")
         Call rpt.AddParam(txtYear140.Text, "YEAR")

         '  รหัสทะเบียน
         Call rpt.AddParam(mrecord_id, "REG_TYPE_ID")
         
         'ประเภทกรมธรรม์
         If chkInsurLaw.value = checked And chkInsurCls.value = checked Then
            Call rpt.AddParam("A", "INSUR_TYPE")
         ElseIf chkInsurLaw.value = checked And chkInsurCls.value <> checked Then
            Call rpt.AddParam("L", "INSUR_TYPE")
         ElseIf chkInsurLaw.value <> checked And chkInsurCls.value = checked Then
            Call rpt.AddParam("C", "INSUR_TYPE")
         End If
         
         If cboClsInsurType.Text = modConstants.INSUR_CLS1_PRICE_NAME Then
            Call rpt.AddParam("1", "INSUR_CLS_TYPE")
         ElseIf cboClsInsurType.Text = modConstants.INSUR_CLS2_PRICE_NAME Then
            Call rpt.AddParam("2", "INSUR_CLS_TYPE")
         ElseIf cboClsInsurType.Text = modConstants.INSUR_CLS3_PRICE_NAME Then
            Call rpt.AddParam("3", "INSUR_CLS_TYPE")
         ElseIf cboClsInsurType.Text = modConstants.INSUR_CLS3_PRICE_PLUS_NAME Then
            Call rpt.AddParam("4", "INSUR_CLS_TYPE")
         Else
            Call rpt.AddParam("", "INSUR_CLS_TYPE")
         End If

         '  อายุการใช้งาน
         For i = 0 To 2
            If optUsage11(i).value = True Then
               Call rpt.AddParam((i + 1), "SERVICE_OPTION")
               Exit For
            End If
         Next i
         If txtUsage11(1).Text <> "" Then
            Call rpt.AddParam(txtUsage11(1).Text, "ECO_LIFE_MOF")
         ElseIf txtUsage11(2).Text <> "" Then
            Call rpt.AddParam(txtUsage11(2).Text, "ECO_LIFE_MOF")
         Else
            Call rpt.AddParam("", "ECO_LIFE_MOF")
         End If
         
         'หน่วยงานต้นสังกัดฯ
         If mskOrgCode140(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(Format_Org(mskOrgCode140(0).Text, False), "ORG_CODE_FR")
         Else
            Call rpt.AddParam("", "ORG_CODE_FR")
         End If
         If mskOrgCode140(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(Format_Org(mskOrgCode140(1).Text, False), "ORG_CODE_TO")
         Else
            Call rpt.AddParam("", "ORG_CODE_TO")
         End If
         
'************************  EMSR109  ******************************************
      Case "EMSR109"
         
         Set rpt = New clsRptEMSR109
         Set rpt.CGridArray = mCArray_RegisterType
         
          '  TAX DATE
         Call GetIndexOfCboMonth(cboTax_Date(1), month)
         Call rpt.AddParam(month, "TAX_MONTH")

         '  รหัสทะเบียน
         Call rpt.AddParam(mrecord_id, "REG_TYPE_ID")

         '  อายุการใช้งาน
         For i = 0 To 2
            If optUsage11(i).value = True Then
               Org_ID = i + 1
               Call rpt.AddParam(Org_ID, "SERVICE_OPTION")
               Exit For
            End If
         Next i
         If txtUsage11(1).Text <> "" Then
            Call rpt.AddParam(txtUsage11(1).Text, "ECO_LIFE_MOF")
         ElseIf txtUsage11(2).Text <> "" Then
            Call rpt.AddParam(txtUsage11(2).Text, "ECO_LIFE_MOF")
         Else
            Call rpt.AddParam("", "ECO_LIFE_MOF")
         End If
                  
         
'************************  EMSR110  ******************************************
      Case "EMSR110"
      
'************************  EMSR102  ******************************************
      Case "EMSR102"
      
'************************  EMSR111  ******************************************
      Case "EMSR111"
      
         Set rpt = New clsRptEMSR111
         Set rpt.CGridArray = mCArray_RegisterType
         
         
         '  อายุการใช้งาน
         For i = 0 To 2
            If optUsage11(i).value = True Then
               Org_ID = i + 1
               Call rpt.AddParam(Org_ID, "SERVICE_OPTION")
               Exit For
            End If
         Next i
         If txtUsage11(1).Text <> "" Then
            Call rpt.AddParam(txtUsage11(1).Text, "ECO_LIFE_MOF")
         ElseIf txtUsage11(2).Text <> "" Then
            Call rpt.AddParam(txtUsage11(2).Text, "ECO_LIFE_MOF")
         Else
            Call rpt.AddParam("", "ECO_LIFE_MOF")
         End If
         
         If mskOrgid111(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(Format_Org(mskOrgid111(0).Text, False), "ORG_CODE_FR")
         Else
            Call rpt.AddParam("", "ORG_CODE_FR")
         End If
         If mskOrgid111(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(Format_Org(mskOrgid111(1).Text, False), "ORG_CODE_TO")
         Else
            Call rpt.AddParam("", "ORG_CODE_TO")
         End If
         

'************************  EMSR112  ******************************************
      Case "EMSR112"
         
         Set rpt = New clsRptEMSR112
         
         '  sort Order
         If cboSort.listindex = 0 Then
            StrService_Opt = "1"
         ElseIf cboSort.listindex = 1 Then
            StrService_Opt = "2"
         End If
         Call rpt.AddParam(StrService_Opt, "SERVICE_OPTION")
         
'************************  EMSR113  ******************************************
      Case "EMSR113"
      
         Set rpt = New clsRptEMSR113
         
         Set rpt.CGridArray = mCArray_RegisterType
         If mOrgId <> "" Then
            Call rpt.AddParam(mOrgId, "ORG_ID")
         Else
            Call rpt.AddParam("", "ORG_ID")
         End If
         
      
'************************  EMSR114  ******************************************
      Case "EMSR114"
         Set rpt = New clsRptEMSR114
         
         
'************************  EMSR115  ******************************************
      Case "EMSR115"
         
         Set rpt = New clsRptEMSR115
         
        '  Organize
         If mOrgId <> "" Then
            Call rpt.AddParam(mOrgId, "ORG_ID")
         Else
            Call rpt.AddParam("", "ORG_ID")
         End If
         
'************************  EMSR116  ******************************************
      Case "EMSR116"
         Set rpt = New clsRptEMSR116
         Dim taxmonth As String
          '  TAX DATE
         Call GetIndexOfCboMonth(cboTax_Date(0), taxmonth)
         Call rpt.AddParam(taxmonth, "TAX_MONTH")
         
         '  Organize
         If mOrgId <> "" Then
            Call rpt.AddParam(mOrgId, "ORG_ID")
         Else
            Call rpt.AddParam("", "ORG_ID")
         End If
         
         
      Case "EMSR117"
         'Set rpt = New clsRptEMSR117_3
         Set rpt = New clsRptEMSR117
         
         ' ประเภทเงินเครื่องจักรกล
         If cboBgType.Text = WORK_FUND_DESC Then
            BudgetEquipType = "F"
         ElseIf cboBgType.Text = WORK_BUDGET_DESC Then
            BudgetEquipType = "B"
         Else
            BudgetEquipType = ""
         End If
         
         Call rpt.AddParam(BudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(cboBgType.Text, "BUDGET_EQUIP_NAME")
         
         Call rpt.AddParam(txtBudgetYr1.Text, "BUDGET_YEAR")
         ' Organize
                 
         If mskOrgCode117(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(Replace(mskOrgCode117(0).Text, "-", ""), "FROM_ORG_CODE")
            Call rpt.AddParam(Replace(mskOrgCode117(0).Text, "-", ""), "ORG_FULLCODE_FROM")
            Call rpt.AddParam(Replace(mskOrgCode117(0).Text, "-", ""), "ORG_NAME_FROM")
         Else
            Call rpt.AddParam("", "FROM_ORG_CODE")
            Call rpt.AddParam("", "ORG_FULLCODE_FROM")
            Call rpt.AddParam("", "ORG_NAME_FROM")
         End If
         If mskOrgCode117(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(Replace(mskOrgCode117(1).Text, "-", ""), "TO_ORG_CODE")
            Call rpt.AddParam(Replace(mskOrgCode117(1).Text, "-", ""), "ORG_FULLCODE_TO")
            Call rpt.AddParam(Replace(mskOrgCode117(0).Text, "-", ""), "ORG_NAME_TO")
         Else
            Call rpt.AddParam("", "TO_ORG_CODE")
            Call rpt.AddParam("", "ORG_FULLCODE_TO")
            Call rpt.AddParam("", "ORG_FULLCODE_TO")
         End If
         
         '   ประเภทเครื่องจักร
         If optIn.value = True Then
            Call rpt.AddParam("Y", "RENT_COND_CODE")   'rent เช่า
         ElseIf optOut.value = True Then
            Call rpt.AddParam("N", "RENT_COND_CODE")   'สนับสนุน
         End If
         
         
         Call GetIndexOfCboBudgetMonth(cboMonth117, month)
         Call rpt.AddParam(month, "MONTH_FROM")
         Call rpt.AddParam(month, "MONTH_TO")
         
         If cboOrgTask.listindex > -1 Then
            Call rpt.AddParam(mOrgtask(cboOrgTask.listindex, 0), "ORG_TASK_CODE")
            Call rpt.AddParam(mOrgtask(cboOrgTask.listindex, 1), "ORG_TASK_NAME")
         Else
            Call rpt.AddParam("", "ORG_TASK_CODE")
            Call rpt.AddParam("", "ORG_TASK_NAME")
         End If


'************************  EMSR118  ******************************************
      Case "EMSR118"
      
         Set rpt = New clsRptEMSR118
         
         
      
'************************  EMSR120  ******************************************
      Case "EMSR120"
      
         Set rpt = New clsRptEMSR120
         
         
      Case "EMSR121"

         Dim tmpCls138 As New clsRptEMSR138
         tmpCls138.Show2Column = True
         tmpCls138.ReportCode = mCurent_key_Report
         Set rpt = tmpCls138
         Call rpt.AddParam("", "EQ_CON_ID")
         Call rpt.AddParam(txtCon_no.Text, "EQ_CON_NO")
         
         
      Case "EMSR122"
      
         Dim cls138 As New clsRptEMSR138
         cls138.Show2Column = False
         cls138.ReportCode = mCurent_key_Report
         Set rpt = cls138
         Call rpt.AddParam("", "EQ_CON_ID")
         Call rpt.AddParam(txtCon_no.Text, "EQ_CON_NO")
        
         
'************************  EMSR123  ******************************************
      Case "EMSR123"
      
         Set rpt = New clsRptEMSR123
         
         If OptType123(0).value Then
            Call rpt.AddParam("EQ_IND", "OPTION_TYPE")
         Else
            Call rpt.AddParam("EQ_STATUS", "OPTION_TYPE")
         End If
         
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         '  ปีงบประมาณ
         Call rpt.AddParam(txtBudgetYr123.Text, "BUDGET_YEAR")
                           
         '  รหัสเครื่องจักร
         If txtEq_Type123(0).Text <> "" Then
            Call rpt.AddParam(txtEq_Type123(0).Text, "EQ_TYPE_CODE_FROM")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_FROM")
         End If
         If txtEq_Type123(1).Text <> "" Then
            Call rpt.AddParam(txtEq_Type123(1).Text, "EQ_TYPE_CODE_TO")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_TO")
         End If
         ' รหัสหน่วยงาน
         If mOrgId <> "" Then
            Call rpt.AddParam(mOrgId, "ORG_ID")
            Call rpt.AddParam(mskOrgid123.Text, "ORG_CODE")
            Call rpt.AddParam(txtDescOrg123.Text, "ORG_NAME")
         Else
            Call rpt.AddParam("", "ORG_ID")
            Call rpt.AddParam("", "ORG_CODE")
            Call rpt.AddParam("", "ORG_NAME")
         End If
         
      Case "EMSR124"
      
         Set rpt = New clsRptEMSR124
         
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(txtYear124.Text, "BUDGET_YEAR")
         
         If OptType124(0).value Then
            Call rpt.AddParam("EQ_IND", "OPTION_TYPE")
         Else
            Call rpt.AddParam("EQ_STATUS", "OPTION_TYPE")
         End If
         
         
         ' Organize
         If mskOrgid124(0).Text <> gConstOrgFormat Then
            mOrgcodeF104_fr = mskOrgid124(0).Text
         Else
            mOrgcodeF104_fr = ""
         End If
         If mskOrgid124(1).Text <> gConstOrgFormat Then
            mOrgcodeF104_to = mskOrgid124(1).Text
         Else
            mOrgcodeF104_to = ""
         End If
         If mOrgcodeF104_fr <> "" Then
            Call rpt.AddParam(mOrgcodeF104_fr, "ORG_CODE_FROM")
            Call rpt.AddParam(txtDescOrg124(0).Text, "ORG_NAME_FROM")
         Else
            Call rpt.AddParam("", "ORG_CODE_FROM")
            Call rpt.AddParam("", "ORG_NAME_FROM")
         End If
         
         If mOrgcodeF104_to <> "" Then
            Call rpt.AddParam(mOrgcodeF104_to, "ORG_CODE_TO")
            Call rpt.AddParam(txtDescOrg124(1).Text, "ORG_NAME_TO")
            
         Else
            Call rpt.AddParam("", "ORG_CODE_TO")
            Call rpt.AddParam("", "ORG_NAME_TO")
         End If
         
'************************  EMSR125  ******************************************
      Case "EMSR125"
      
         Set rpt = New clsRptEMSR125
         
         If OptType125(0).value Then
            Call rpt.AddParam("EQ_IND", "OPTION_TYPE")
         Else
            Call rpt.AddParam("EQ_STATUS", "OPTION_TYPE")
         End If
                  
         '  ปีงบประมาณ
         Call rpt.AddParam(txtBudgetYr125.Text, "BUDGET_YEAR")
         
      
      Case "EMSR126"
      
         Set rpt = New clsRptEMSR126
         
         If OptType126(0).value Then
            Call rpt.AddParam("EQ_IND", "OPTION_TYPE")
         Else
            Call rpt.AddParam("EQ_STATUS", "OPTION_TYPE")
         End If
         
         If OptOrder126(0).value Then
            Call rpt.AddParam("EQ_TYPE", "TYPE_ORDER_BY")
         Else
            Call rpt.AddParam("ORG_CODE", "TYPE_ORDER_BY")
         End If
         
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(txtYear126.Text, "BUDGET_YEAR")
      
         '  รหัสสภาพดัชนี
         If txtEq_ind126(0).Text <> "" Then
            Call rpt.AddParam(txtEq_ind126(0).Text, "EQ_IND_ID_FROM")
         Else
            Call rpt.AddParam("", "EQ_IND_ID_FROM")
         End If
         If txtEq_ind126(1).Text <> "" Then
            Call rpt.AddParam(txtEq_ind126(1).Text, "EQ_IND_ID_TO")
         Else
            Call rpt.AddParam("", "EQ_IND_ID_TO")
         End If
      
         
         '  รหัสเครื่องจักร
         If txtEq_Type126(0).Text <> "" Then
            Call rpt.AddParam(txtEq_Type126(0).Text, "EQ_TYPE_CODE_FROM")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_FROM")
         End If
         If txtEq_Type126(1).Text <> "" Then
            Call rpt.AddParam(txtEq_Type126(1).Text, "EQ_TYPE_CODE_TO")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_TO")
         End If
         
         ' Organize
         If mOrgcodeF104_fr <> "" Then
            Call rpt.AddParam(mOrgcodeF104_fr, "ORG_CODE_FROM")
            Call rpt.AddParam(txtDescOrg126(0).Text, "ORG_NAME_FROM")
         Else
            Call rpt.AddParam("", "ORG_CODE_FROM")
            Call rpt.AddParam("", "ORG_NAME_FROM")
         End If
         
         If mOrgcodeF104_to <> "" Then
            Call rpt.AddParam(mOrgcodeF104_to, "ORG_CODE_TO")
            Call rpt.AddParam(txtDescOrg126(1).Text, "ORG_NAME_TO")
         Else
            Call rpt.AddParam("", "ORG_CODE_TO")
            Call rpt.AddParam("", "ORG_NAME_TO")
         End If
         
      Case "EMSR127"
      
         Set rpt = New clsRptEMSR127
         
         Call rpt.AddParam(get_cboBudgetEquipType(cboBudgetEquipType127), "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(get_cboBudgetEquipTypeDesc(cboBudgetEquipType127), "BUDGET_EQUIP_TYPE_DESC")
         Call rpt.AddParam(txtBudgetYr_new.Text, "BUDGET_YEAR")
         Call rpt.AddParam("1", "SRH_OPTION")
         Call rpt.AddParam("", "SRH_OPTION_NAME")
         If cboMonth(0).listindex < 3 Then
            Call rpt.AddParam(Format$(cboMonth(0).listindex + 10, "00"), "MONTH_OF_DATE")
         Else
            Call rpt.AddParam(Format$(cboMonth(0).listindex - 2, "00"), "MONTH_OF_DATE")
         End If
         
         Call rpt.AddParam(Format_Org(mskOrgid(4).Text, False), "ORG_CODE_FR")
         
         If mOrgId <> "" Then
            Call rpt.AddParam(mOrgId, "ORG_ID")
         Else
            Call rpt.AddParam("", "ORG_ID")
         End If
         
         
        '  รหัสเครื่องจักร
         If txtEN_idfrom_new.Text <> "" Then
            Call rpt.AddParam(txtEN_idfrom_new.Text, "EQ_TYPE_CODE_FROM")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_FROM")
         End If
         If txtEN_idto_new.Text <> "" Then
            Call rpt.AddParam(txtEN_idto_new.Text, "EQ_TYPE_CODE_TO")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_TO")
         End If
         
      Case "EMSR128"
         Set rpt = New clsRptEMSR128
         
         Call rpt.AddParam(get_cboBudgetEquipType(cboBudgetEquipType128), "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(get_cboBudgetEquipTypeDesc(cboBudgetEquipType128), "BUDGET_EQUIP_TYPE_DESC")
         
         If txtEqTypeCode20_From.Text <> "" Then
            Call rpt.AddParam(txtEqTypeCode20_From.Text, "EQ_TYPE_CODE_FROM")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_FROM")
         End If
         If txtEqTypeCode20_To.Text <> "" Then
            Call rpt.AddParam(txtEqTypeCode20_To.Text, "EQ_TYPE_CODE_TO")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_TO")
         End If
         
      Case "EMSR129"
         Set rpt = New clsRptEMSR129
         
         Call rpt.AddParam(get_cboBudgetEquipType(cboBudgetEquipType129), "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(get_cboBudgetEquipTypeDesc(cboBudgetEquipType129), "BUDGET_EQUIP_TYPE_DESC")
         
         If mskOrgid129(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid129(0).Text, "ORG_FROM")
            Call rpt.AddParam(txtDescOrg129(0).Text, "ORG_NAME_FROM")
         Else
            Call rpt.AddParam("", "ORG_FROM")
            Call rpt.AddParam("", "ORG_NAME_FROM")
         End If
         If mskOrgid129(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid129(1).Text, "ORG_TO")
            Call rpt.AddParam(txtDescOrg129(1).Text, "ORG_NAME_TO")
         Else
            Call rpt.AddParam("", "ORG_TO")
            Call rpt.AddParam("", "ORG_NAME_TO")
         End If
         
     Case "EMSR130"

         Set rpt = New clsRptEMSR130

         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(gCurrBudgetEquipDesc, "BUDGET_EQUIP_TYPE_DESC")
         Call rpt.AddParam(txtYear130.Text, "BUDGET_YEAR")

         If cboLock.listindex > 0 Then
            LockReasonCode = mCArray_Lock(cboLock.listindex, COL_LOCK.Lock_Reason_Code)
            LockReasonName = cboLock.Text
            Call rpt.AddParam(LockReasonCode, "LOCK_REASON_CODE")
            Call rpt.AddParam(LockReasonName, "LOCK_REASON_NAME")
         Else
            Call rpt.AddParam("", "LOCK_REASON_CODE")
            Call rpt.AddParam("", "LOCK_REASON_NAME")
         End If

         If Trim$(mskDate(0).Text) <> gConstMskDate Then
            StartDate = DateDMY2YMD(mskDate(0).Text)
            Call rpt.AddParam(StartDate, "FROM_DOC_DATE")
         Else
            Call rpt.AddParam("", "FROM_DOC_DATE")
         End If
         If Trim$(mskDate(1).Text) <> gConstMskDate Then
            EndDate = DateDMY2YMD(mskDate(1).Text)
            Call rpt.AddParam(EndDate, "TO_DOC_DATE")
         Else
            Call rpt.AddParam("", "TO_DOC_DATE")
         End If

         If mskOrgid130(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid130(0).Text, "FROM_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc130(0).Text, "FROM_ORG_NAME")
         Else
            Call rpt.AddParam("", "FROM_ORG_CODE")
            Call rpt.AddParam("", "FROM_ORG_NAME")
         End If
         If mskOrgid130(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid130(1).Text, "TO_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc130(1).Text, "TO_ORG_NAME")
         Else
            Call rpt.AddParam("", "TO_ORG_CODE")
            Call rpt.AddParam("", "TO_ORG_NAME")
         End If

      Case "EMSR131"

         Set rpt = New clsRptEMSR131

         If mskOrgid131(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid131(0).Text, "FROM_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc131(0).Text, "FROM_ORG_NAME")
         Else
            Call rpt.AddParam("", "FROM_ORG_CODE")
            Call rpt.AddParam("", "FROM_ORG_NAME")
         End If
         If mskOrgid131(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid131(1).Text, "TO_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc131(1).Text, "TO_ORG_NAME")
         Else
            Call rpt.AddParam("", "TO_ORG_CODE")
            Call rpt.AddParam("", "TO_ORG_NAME")
         End If

         If txtEN_From.Text <> "" Then
            Call rpt.AddParam(txtEN_From.Text, "FROM_EQ_TYPE_CODE")
         Else
            Call rpt.AddParam("", "FROM_EQ_TYPE_CODE")
         End If
         If txtEN_To.Text <> "" Then
            Call rpt.AddParam(txtEN_To.Text, "TO_EQ_TYPE_CODE")
         Else
            Call rpt.AddParam("", "TO_EQ_TYPE_CODE")
         End If

         If Trim$(mskDate(2).Text) <> gConstMskDate Then
            StartDate = DateDMY2YMD(mskDate(2).Text)
            Call rpt.AddParam(StartDate, "FROM_EXP_DATE")
         Else
            Call rpt.AddParam("", "FROM_EXP_DATE")
         End If
         If Trim$(mskDate(3).Text) <> gConstMskDate Then
            EndDate = DateDMY2YMD(mskDate(3).Text)
            Call rpt.AddParam(EndDate, "TO_EXP_DATE")
         Else
            Call rpt.AddParam("", "TO_EXP_DATE")
         End If

         If cboStatus.listindex > 0 Then
            Call rpt.AddParam(cboStatus.listindex, "SRH_OPTION")
            Call rpt.AddParam(cboStatus.Text, "SRH_OPTION_NAME")
         Else
            Call rpt.AddParam("", "SRH_OPTION")
            Call rpt.AddParam("", "SRH_OPTION_NAME")
         End If
      
      Case "EMSR132"
         Set rpt = New clsRptEMSR132
         
         Call rpt.AddParam(Trim$(txtBudgetYear132.Text), "BUDGET_YEAR")
         
         If mskOrgCode132(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(Replace(mskOrgCode132(0).Text, "-", ""), "FROM_ORG_CODE")
         Else
            Call rpt.AddParam("", "FROM_ORG_CODE")
         End If
         If mskOrgCode132(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(Replace(mskOrgCode132(1).Text, "-", ""), "TO_ORG_CODE")
         Else
            Call rpt.AddParam("", "TO_ORG_CODE")
         End If
     
         If optIn.value = True Then
            Call rpt.AddParam("Y", "RENT_COND_CODE")     'เช่า
         ElseIf optOut.value = True Then
            Call rpt.AddParam("N", "RENT_COND_CODE")     'สนับสนุน
         End If
         
          If cboBgType.Text = WORK_FUND_DESC Then
            BudgetEquipType = "F"
         ElseIf cboBgType.Text = WORK_BUDGET_DESC Then
            BudgetEquipType = "B"
         Else
            BudgetEquipType = ""
         End If
         
         Call rpt.AddParam(BudgetEquipType, "BUDGET_EQUIP_TYPE")
         
         Call GetIndexOfCboBudgetMonth(cboMonth132_start, month)
         Call rpt.AddParam(month, "MONTH_SRH_FROM")
         
         Call GetIndexOfCboBudgetMonth(cboMonth132_end, month)
         Call rpt.AddParam(month, "MONTH_SRH_TO")
         
         If cboOrgTask.listindex > -1 Then
            Call rpt.AddParam(mOrgtask(cboOrgTask.listindex, 0), "ORG_TASK_CODE")
            Call rpt.AddParam(mOrgtask(cboOrgTask.listindex, 1), "ORG_TASK_NAME")
         Else
            Call rpt.AddParam("", "ORG_TASK_CODE")
            Call rpt.AddParam("", "ORG_TASK_NAME")
         End If

      Case "EMSR133"

         Set rpt = New clsRptEMSR133
         Set rpt.CGridArray = mCArray_RegisterType
         
         If mskOrgid133(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid133(0).Text, "FROM_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc133(0).Text, "FROM_ORG_NAME")
         Else
            Call rpt.AddParam("", "FROM_ORG_CODE")
            Call rpt.AddParam("", "FROM_ORG_NAME")
         End If
         If mskOrgid133(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid133(1).Text, "TO_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc133(1).Text, "TO_ORG_NAME")
         Else
            Call rpt.AddParam("", "TO_ORG_CODE")
            Call rpt.AddParam("", "TO_ORG_NAME")
         End If
      
   
      Case "EMSR134"
   
         Set rpt = New clsRptEMSR134
         Set rpt.CGridArray = mCArray_RegisterType
         Dim tmpMonth As String
         If mskOrgid134(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid134(0).Text, "FROM_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc134(0).Text, "FROM_ORG_NAME")
         Else
            Call rpt.AddParam("", "FROM_ORG_CODE")
            Call rpt.AddParam("", "FROM_ORG_NAME")
         End If
         If mskOrgid134(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid134(1).Text, "TO_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc134(1).Text, "TO_ORG_NAME")
         Else
            Call rpt.AddParam("", "TO_ORG_CODE")
            Call rpt.AddParam("", "TO_ORG_NAME")
         End If
         Call GetIndexOfCboMonth(cboMonth(1), tmpMonth)
         
         Call rpt.AddParam(tmpMonth, "FROM_MONTH")
         Call rpt.AddParam(cboMonth(1).Text, "FROM_MONTH_NAME")
         
         If cboMonth(2).listindex <> -1 Then
            Call GetIndexOfCboMonth(cboMonth(2), tmpMonth)
            Call rpt.AddParam(tmpMonth, "TO_MONTH")
            Call rpt.AddParam(cboMonth(2).Text, "TO_MONTH_NAME")
         Else
            Call rpt.AddParam("", "TO_MONTH")
            Call rpt.AddParam("", "TO_MONTH_NAME")
         End If
   
         If optYear(0).value = True Then
            Call rpt.AddParam("1", "SRH_OPTION")
         ElseIf optYear(1).value = True Then
            Call rpt.AddParam("2", "SRH_OPTION")
            Call rpt.AddParam(txtYear(1).Text, "ECO_LIFE_MOF")
         Else
            Call rpt.AddParam("3", "SRH_OPTION")
            Call rpt.AddParam(txtYear(2).Text, "ECO_LIFE_MOF")
         End If
   
      Case "EMSR135"
   
         Set rpt = New clsRptEMSR135

         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(mDoh_ID, "DOH_ID")
         
      Case "EMSR136"
         
         Set rpt = New clsRptEMSR136
         
         If mskOrgid136(0).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid136(0).Text, "FROM_SEND_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc136(0).Text, "FROM_SEND_ORG_NAME")
         Else
            Call rpt.AddParam("", "FROM_SEND_ORG_CODE")
            Call rpt.AddParam("", "FROM_SEND_ORG_NAME")
         End If
         If mskOrgid136(1).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid136(1).Text, "TO_SEND_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc136(1).Text, "TO_SEND_ORG_NAME")
         Else
            Call rpt.AddParam("", "TO_SEND_ORG_CODE")
            Call rpt.AddParam("", "TO_SEND_ORG_NAME")
         End If

         If mskOrgid136(2).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid136(2).Text, "FROM_REC_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc136(2).Text, "FROM_REC_ORG_NAME")
         Else
            Call rpt.AddParam("", "FROM_REC_ORG_CODE")
            Call rpt.AddParam("", "FROM_REC_ORG_NAME")
         End If
         If mskOrgid136(3).Text <> gConstOrgFormat Then
            Call rpt.AddParam(mskOrgid136(3).Text, "TO_REC_ORG_CODE")
            Call rpt.AddParam(txtOrg_Desc136(3).Text, "TO_REC_ORG_NAME")
         Else
            Call rpt.AddParam("", "TO_REC_ORG_CODE")
            Call rpt.AddParam("", "TO_REC_ORG_NAME")
         End If
      
         
         Call GetIndexOfCboBudgetMonth(cboMonth(3), month)
         If Trim$(cboMonth(3).Text) <> "" Then
            Call rpt.AddParam(month, "FROM_SEND_MONTH")
            Call rpt.AddParam(cboMonth(3).Text, "FROM_SEND_MONTH_NAME")
         Else
            Call rpt.AddParam("", "FROM_SEND_MONTH")
            Call rpt.AddParam("", "FROM_SEND_MONTH_NAME")
         End If
         
         Call GetIndexOfCboBudgetMonth(cboMonth(6), month)
         If Trim$(cboMonth(6).Text) <> "" Then
            Call rpt.AddParam(month, "TO_SEND_MONTH")
            Call rpt.AddParam(cboMonth(6).Text, "TO_SEND_MONTH_NAME")
         Else
            Call rpt.AddParam("", "TO_SEND_MONTH")
            Call rpt.AddParam("", "TO_SEND_MONTH_NAME")
         End If
         
         
         Call rpt.AddParam(txtYear136.Text, "BUDGET_YEAR")

      Case "EMSR137"
         Set rpt = New clsRptEMSR137
         
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         
         If txtEqTypeCode31_From.Text <> "" Then
            Call rpt.AddParam(txtEqTypeCode31_From.Text, "EQ_TYPE_CODE_FR")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_FR")
         End If
         If txtEqTypeCode31_To.Text <> "" Then
            Call rpt.AddParam(txtEqTypeCode31_To.Text, "EQ_TYPE_CODE_TO")
         Else
            Call rpt.AddParam("", "EQ_TYPE_CODE_TO")
         End If
         
      Case "EMSR139"
   
         Set rpt = New clsRptEMSR139

         'Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         'Call rpt.AddParam(gCurrBudgetEquipDesc, "BUDGET_EQUIP_TYPE_DESC")
         'Call rpt.AddParam(txtYear130.Text, "BUDGET_YEAR")

         If cboStopUse.listindex = COL_STOP_USE.All Then
            Call rpt.AddParam("", "STOP_USE_FLAG")
         ElseIf cboStopUse.listindex = COL_STOP_USE.Stop_Use Then
            Call rpt.AddParam("Y", "STOP_USE_FLAG")
         ElseIf cboStopUse.listindex = COL_STOP_USE.No_Stop_Use Then
            Call rpt.AddParam("N", "STOP_USE_FLAG")
         End If
         
         If Trim$(mskDate(4).Text) <> gConstMskDate Then
            StartDate = DateDMY2YMD(mskDate(4).Text)
            Call rpt.AddParam(StartDate, "DISPOSAL_DATE_FR")
         Else
            Call rpt.AddParam("", "DISPOSAL_DATE_FR")
         End If
         If Trim$(mskDate(5).Text) <> gConstMskDate Then
            EndDate = DateDMY2YMD(mskDate(5).Text)
            Call rpt.AddParam(EndDate, "DISPOSAL_DATE_TO")
         Else
            Call rpt.AddParam("", "DISPOSAL_DATE_TO")
         End If

         StartDate = ""
         EndDate = ""
         If Trim$(mskDate(6).Text) <> gConstMskDate Then
            StartDate = DateDMY2YMD(mskDate(6).Text)
            Call rpt.AddParam(StartDate, "STOP_USE_DATE_FR")
         Else
            Call rpt.AddParam("", "STOP_USE_DATE_FR")
         End If
         If Trim$(mskDate(7).Text) <> gConstMskDate Then
            EndDate = DateDMY2YMD(mskDate(7).Text)
            Call rpt.AddParam(EndDate, "STOP_USE_DATE_TO")
         Else
            Call rpt.AddParam("", "STOP_USE_DATE_TO")
         End If
         
   End Select
   
   
   ProcessReport = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessReport")
   Err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function

Private Function Validate_Year(pData As String) As Boolean
On Error GoTo ErrHandle
   
   Validate_Year = False
   
   If Not IsNumeric(pData) Or Len(pData) <> 4 Or val(pData) < 2400 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblyear.Caption, " [YYYY ไม่น้อยกว่า 2400]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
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


Private Function Get_Org(ByRef pmskOrg As String, ByRef pOrgName As String, ByRef pOrgID As String, ByRef pMsgDetail As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sDataOrg As String
Dim pData(1) As String
   Get_Org = False
   
   sDataOrg = Format_Org(pmskOrg, False)
   pData(0) = Mid(sDataOrg, 1, 3)
   pData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", pData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", pData(1)) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
'   rcode = gSASc.CallService("E1_GetOrg", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , pMsgDetail) Then GoTo BEFORE_EXIT
   
   'Output Data
   pOrgID = gSaSc.SASDGetValue(rcode, "ORG_ID")
   pOrgName = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   Get_Org = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Get_Org")
   Err.Raise gErrhandler.LastErrNo, "Get_Org", gErrhandler.LastErrMsg
End Function


Private Function LoadDataRecord(Index As Integer) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData(1) As String

Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim pRecID As String
Dim lngColCount As Long
Dim pDataReturn() As String
   LoadDataRecord = False

   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstRegisterType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstRegisterType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_LstRegisterType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")

   If pCode <> 0 Then
      If pCode = RET_DATA_NOT_FOUND Then
         gDetail = pMsg
         MsgBox GetMsg(Load_Data_Fail), vbExclamation
      End If
      GoTo BEFORE_EXIT
   End If
   
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   lngColCount = SASDGetValue(gSaSc, rcode, "COLUMNS")
  
   Rowcount = val(sData)
   

   'cborecord(Index).Clear
   Erase mrecord_code
   ReDim mrecord_code(Rowcount - 1, 3) As String
   For i = 0 To Rowcount - 1
      mrecord_code(i, 0) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_ID", i)
      mrecord_code(i, 1) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_NAME", i)
      mrecord_code(i, 2) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_CODE", i)
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "REG_TYPE_ID", i)
      'Call cborecord(Index).AddItem(mrecord_code(i, 2) & " - " & mrecord_code(i, 1), i)
'      Call cborecord(Index).AddItem(pdata(0) & " - " & mrecord_code(i, 1), i)
   Next i

   LoadDataRecord = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRecord")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRecord", gErrhandler.LastErrMsg
End Function

Private Function Get_DohID(pmskDohno As String, ByRef pDohID As String, ByRef pMsgDetail As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sDataOrg As String
Dim sDatadoh As String
   Get_DohID = False
   
   sDatadoh = Format_Machine(pmskDohno, False)
  
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDatadoh) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
'   rcode = gSASc.CallService("E1_GetEquip", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquip" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , pMsgDetail) Then GoTo BEFORE_EXIT
   
   'Output Data
   pDohID = gSaSc.SASDGetValue(rcode, "DOH_ID")
   'pOrgName = gSASc.SASDGetValue(rcode, "ORG_NAME")

   Get_DohID = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Get_DohID")
   Err.Raise gErrhandler.LastErrNo, "Get_DohID", gErrhandler.LastErrMsg
End Function


Public Function Validate_Combo(pErrCode As Long, cbo As ComboBox, Optional pData As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Validate_Combo = False
   For i = 1 To cbo.ListCount
      If Trim$(cbo.List(i - 1)) = Trim$(cbo.Text) Then
         cbo.listindex = i - 1
         Validate_Combo = True
         Exit Function
      End If
   Next
   pErrCode = ERR_CODE_NO_DATA
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Combo")
   Err.Raise gErrhandler.LastErrNo, "Validate_Combo", gErrhandler.LastErrMsg
End Function

Private Sub SelectFile()
On Error GoTo ErrHandle

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   txtToFile.Text = cmdDialog.FileName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub


Private Sub treeReport_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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

Private Sub ADDTAX_DATE_REPORT(sForm As Form, Optional Index As Integer)
Dim i As Integer

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With sForm.cboTax_Date(Index)
      .Clear
      For i = 1 To 12
         .AddItem LongMonthTH(i)
      Next

   End With
End Sub

Private Sub treeReport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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


Private Sub txtBudgetYr_new_Click()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtBudgetYr_new)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYr_new_Click")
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

Private Sub txtEN_idfrom_new_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEN_idfrom_new)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEN_idfrom_new_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEN_idto_new_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEN_idto_new)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEN_idto_new_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_ind126_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_ind126(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_ind126_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_ind126_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If OptType126(1).value Then
   
   If (KeyCode <> Asc("A")) And (KeyCode <> Asc("B")) And (KeyCode <> Asc("C")) _
      And (KeyCode <> Asc("D")) And (KeyCode <> Asc("E")) And (KeyCode <> Asc("F")) And (KeyCode <> vbKeyBack) Then
        KeyCode = 0
   End If
   
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_ind126_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_ind126_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 If OptType126(0).value Then
    If (KeyAscii < Asc("0") Or KeyAscii > Asc("5")) And (KeyAscii <> vbKeyBack) Then
         KeyAscii = 0
    End If
 Else
 
   If (KeyAscii <> Asc("A")) And (KeyAscii <> Asc("B")) And (KeyAscii <> Asc("C")) _
      And (KeyAscii <> Asc("D")) And (KeyAscii <> Asc("E")) And (KeyAscii <> Asc("F")) And (KeyAscii <> vbKeyBack) Then
        KeyAscii = 0
   End If
 
 
 End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_ind126_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type126_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_Type126(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type126_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode20_From_Click()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEqTypeCode20_From)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode20_From_Click")
   Err.Raise gErrhandler.LastErrNo, "txtEqTypeCode20_From_Click", gErrhandler.LastErrMsg
End Sub

Private Sub txtEqTypeCode20_To_Click()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEqTypeCode20_To)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode20_To_Click")
   Err.Raise gErrhandler.LastErrNo, "txtEqTypeCode20_To_Click", gErrhandler.LastErrMsg
End Sub


Private Sub txtYear124_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear124)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear124_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtYear124_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear126_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear126)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear126_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub init_cboBudgetEquipType(ByVal cbo As ComboBox)
   cbo.Clear
   cbo.AddItem WORK_FUND_DESC
   cbo.AddItem WORK_BUDGET_DESC
   cbo.AddItem WORK_ALL_DESC
End Sub
Private Function get_cboBudgetEquipType(ByVal cbo As ComboBox) As String
   Select Case cbo.listindex
      Case 0: get_cboBudgetEquipType = gBudgetEquipType.NonGov_Code
      Case 1: get_cboBudgetEquipType = gBudgetEquipType.Gov_Code
      Case 2: get_cboBudgetEquipType = ""
   End Select
End Function
Private Function get_cboBudgetEquipTypeDesc(ByVal cbo As ComboBox) As String
   Select Case cbo.listindex
      Case 0: get_cboBudgetEquipTypeDesc = gBudgetEquipType.NonGov_Desc
      Case 1: get_cboBudgetEquipTypeDesc = gBudgetEquipType.Gov_Desc
      Case 2: get_cboBudgetEquipTypeDesc = "ทั้งหมด"
   End Select
End Function
Private Sub set_cboBudgetEquipType(ByVal cbo As ComboBox, ByVal BudgetEquipType As String)
   Select Case BudgetEquipType
      Case "F"
         cbo.listindex = 0
      Case "B"
         cbo.listindex = 1
      Case Else
         cbo.listindex = 2
   End Select
End Sub
Private Function validate_cboBudgetEquipType(ByVal cbo As ComboBox, ByVal isRequired As Boolean) As Boolean
   If isRequired Then
      If cbo.listindex < 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         validate_cboBudgetEquipType = False
         Exit Function
      End If
   End If
   validate_cboBudgetEquipType = True
End Function
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      If (TypeOf obj Is MaskEdBox) Then
            obj.Text = ClearMskEd(obj)
      End If
      If (TypeOf obj Is ComboBox) Then
            obj.listindex = -1
      End If
      If (TypeOf obj Is CheckBox) Then
            obj.value = 0
      End If
      
   Next obj
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub optYear_Click(Index As Integer)
On Error GoTo ErrHandle
   
   With txtYear
      .Item(1).enabled = False
      .Item(2).enabled = False
      .Item(1).Text = ""
      .Item(2).Text = ""
      If Index > 0 Then
         .Item(Index).enabled = True
         .Item(Index).SetFocus
      End If
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function initGrid()
On Error GoTo ErrHandle

   Call InitGrid_Register_Type(grdData108, mCGridEX_108, mCArray_108)
   Call InitGrid_Register_Type(grdData109, mCGridEX_109, mCArray_109)
   Call InitGrid_Register_Type(grdData111, mCGridEX_111, mCArray_111)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Function

Private Function InitGrid_Register_Type(grd As GridEx, cGrid As CGridEX, cArray As CgrdArray)
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set cGrid = New CGridEX
   Set cArray = New CgrdArray

   Call Grid_Init_Default(grd, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทจดทะเบียน", 4, jgexAlignLeft)
  
   m_TotalWidth = 6

   Call modUtil.CrateGrid(grd, m_GXColumns, m_TotalWidth, 400)
   Call cArray.init(CONST_COL_COUNT_REGISTER_TYPE)
   Call cGrid.InitObject(grd, cArray, , False)

   cGrid.AutoSortColumn = False
   cGrid.NotColumnResize = True
   grd.AllowEdit = True

   grd.Columns(1).Width = 345
   grd.Columns(2).Width = 420
   grd.Columns(3).Width = 3735

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid_Register_Type")
   Err.Raise gErrhandler.LastErrNo, "InitGrid_Register_Type", gErrhandler.LastErrMsg
End Function
