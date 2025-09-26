VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSR001 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   12960
   ClientLeft      =   915
   ClientTop       =   795
   ClientWidth     =   13590
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   12960
   ScaleWidth      =   13590
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "511"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2085
      Index           =   7
      Left            =   11910
      TabIndex        =   195
      Top             =   3510
      Width           =   4965
      Begin VB.CommandButton cmdDOH 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   3660
         TabIndex        =   196
         TabStop         =   0   'False
         Top             =   780
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDOH 
         Height          =   300
         Index           =   0
         Left            =   2190
         TabIndex        =   197
         Top             =   780
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDOH 
         BackColor       =   &H00C0FFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   570
         TabIndex        =   198
         Top             =   780
         Width           =   1560
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "509"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2505
      Index           =   3
      Left            =   11910
      TabIndex        =   51
      Top             =   3000
      Width           =   4965
      Begin VB.CommandButton cmdEq_Type509 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   1770
         Width           =   350
      End
      Begin VB.CommandButton cmdEq_Type509 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   1245
         Width           =   350
      End
      Begin EMS.SmartTextBox txtYear_509 
         Height          =   315
         Left            =   1710
         TabIndex        =   52
         Top             =   780
         Width           =   660
         _ExtentX        =   1164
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
      Begin EMS.SmartTextBox txtDescEq_Type_509 
         Height          =   315
         Index           =   0
         Left            =   2790
         TabIndex        =   55
         Top             =   1245
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEq_Type_509 
         Height          =   315
         Index           =   0
         Left            =   1710
         TabIndex        =   56
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtDescEq_Type_509 
         Height          =   315
         Index           =   1
         Left            =   2790
         TabIndex        =   57
         Top             =   1770
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEq_Type_509 
         Height          =   315
         Index           =   1
         Left            =   1710
         TabIndex        =   58
         Top             =   1770
         Width           =   660
         _ExtentX        =   1164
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   450
         TabIndex        =   61
         Top             =   1815
         Width           =   1215
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภทเครื่อง จักรกล จาก"
         Height          =   375
         Left            =   60
         TabIndex        =   60
         Top             =   1215
         Width           =   1605
      End
      Begin VB.Label Label11 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   345
         TabIndex        =   59
         Top             =   810
         Width           =   1320
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "507"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5535
      Index           =   2
      Left            =   11940
      TabIndex        =   40
      Top             =   2460
      Width           =   5865
      Begin EMS.SmartTextBox txtOrgDesc_507 
         Height          =   315
         Index           =   1
         Left            =   2820
         TabIndex        =   50
         Top             =   1755
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtOrgDesc_507 
         Height          =   315
         Index           =   0
         Left            =   2820
         TabIndex        =   49
         Top             =   1230
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin VB.CommandButton cmdFindOrg_507 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2430
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   1755
         Width           =   350
      End
      Begin VB.CommandButton cmdFindOrg_507 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2430
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   1230
         Width           =   350
      End
      Begin EMS.SmartTextBox txtYear_507 
         Height          =   315
         Left            =   1755
         TabIndex        =   43
         Top             =   720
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
      Begin MSMask.MaskEdBox mskOrg_507 
         Height          =   285
         Index           =   0
         Left            =   1740
         TabIndex        =   46
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_507 
         Height          =   285
         Index           =   1
         Left            =   1740
         TabIndex        =   48
         Top             =   1770
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   270
         TabIndex        =   47
         Top             =   1815
         Width           =   1440
      End
      Begin VB.Label lblOrgFrom_507 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   105
         TabIndex        =   45
         Top             =   1185
         Width           =   1605
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   270
         TabIndex        =   44
         Top             =   750
         Width           =   1440
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "510"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2265
      Index           =   4
      Left            =   11940
      TabIndex        =   62
      Top             =   3750
      Width           =   4965
      Begin VB.CommandButton cmdFindOrg_510 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   66
         TabStop         =   0   'False
         Top             =   1260
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg_510 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   65
         TabStop         =   0   'False
         Top             =   1770
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgDesc_510 
         Height          =   315
         Index           =   1
         Left            =   2820
         TabIndex        =   63
         Top             =   1770
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtOrgDesc_510 
         Height          =   315
         Index           =   0
         Left            =   2820
         TabIndex        =   64
         Top             =   1260
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtYear_510 
         Height          =   315
         Left            =   1710
         TabIndex        =   67
         Top             =   780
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
      Begin MSMask.MaskEdBox mskOrg_510 
         Height          =   285
         Index           =   0
         Left            =   1710
         TabIndex        =   68
         Top             =   1275
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_510 
         Height          =   285
         Index           =   1
         Left            =   1710
         TabIndex        =   69
         Top             =   1785
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label17 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   345
         TabIndex        =   72
         Top             =   810
         Width           =   1320
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   390
         TabIndex        =   71
         Top             =   1215
         Width           =   1275
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   450
         TabIndex        =   70
         Top             =   1815
         Width           =   1215
      End
   End
   Begin VB.Frame fraReportCondition 
      BackColor       =   &H00C0FFFF&
      Caption         =   "fraReportCondition"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   9075
      Left            =   930
      TabIndex        =   110
      Top             =   1230
      Visible         =   0   'False
      Width           =   11070
      Begin VB.ComboBox cboPlanRepairEqStatus 
         Height          =   315
         Left            =   7500
         Style           =   2  'Dropdown List
         TabIndex        =   211
         Top             =   5355
         Visible         =   0   'False
         Width           =   2130
      End
      Begin VB.CommandButton cmdEqSystem 
         Caption         =   "..."
         Height          =   300
         Left            =   2670
         TabIndex        =   207
         Top             =   8100
         Width           =   375
      End
      Begin VB.CommandButton cmdEqModel 
         Caption         =   "..."
         Height          =   300
         Left            =   2655
         TabIndex        =   203
         Top             =   7740
         Width           =   375
      End
      Begin VB.CommandButton cmdDOH 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   3450
         TabIndex        =   199
         TabStop         =   0   'False
         Top             =   7350
         Width           =   375
      End
      Begin VB.ComboBox cboComponent 
         Height          =   315
         Left            =   7500
         Style           =   2  'Dropdown List
         TabIndex        =   193
         Top             =   4950
         Visible         =   0   'False
         Width           =   3210
      End
      Begin VB.CheckBox chkAllOrg 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รวมทุกศูนย์ครื่องจักรกล"
         Height          =   315
         Left            =   5760
         TabIndex        =   192
         Top             =   4470
         Width           =   2865
      End
      Begin VB.CommandButton cmdEqType 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2745
         TabIndex        =   189
         TabStop         =   0   'False
         Top             =   2295
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CheckBox chkFlagForTrans 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แสดงประวัติก่อนโอนเข้างานเงินทุน"
         Height          =   315
         Left            =   5775
         TabIndex        =   183
         Top             =   4005
         Width           =   2865
      End
      Begin VB.ComboBox cboServiceCar 
         Height          =   315
         Left            =   6780
         Style           =   2  'Dropdown List
         TabIndex        =   179
         Top             =   3165
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.ComboBox cboServiceType 
         Height          =   315
         Left            =   6765
         Style           =   2  'Dropdown List
         TabIndex        =   177
         Top             =   2805
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.CommandButton cmdEqMake 
         Caption         =   "..."
         Height          =   315
         Left            =   7470
         TabIndex        =   173
         TabStop         =   0   'False
         Top             =   2415
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton cmdPartMake 
         Caption         =   "..."
         Height          =   315
         Left            =   7785
         TabIndex        =   166
         TabStop         =   0   'False
         Top             =   1110
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton cmdPart 
         Caption         =   "..."
         Height          =   315
         Left            =   7785
         TabIndex        =   163
         TabStop         =   0   'False
         Top             =   690
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ComboBox cboJobType 
         Height          =   315
         Left            =   6780
         Style           =   2  'Dropdown List
         TabIndex        =   161
         Top             =   330
         Visible         =   0   'False
         Width           =   3210
      End
      Begin VB.ComboBox cboFlagOwner 
         Height          =   315
         Left            =   1995
         Style           =   2  'Dropdown List
         TabIndex        =   159
         Top             =   6960
         Visible         =   0   'False
         Width           =   1710
      End
      Begin VB.CommandButton cmdDocNo 
         Caption         =   "..."
         Height          =   315
         Left            =   3285
         Style           =   1  'Graphical
         TabIndex        =   156
         TabStop         =   0   'False
         Top             =   6570
         Width           =   375
      End
      Begin VB.ComboBox cboServicePrivateType 
         Height          =   315
         Left            =   2820
         Style           =   2  'Dropdown List
         TabIndex        =   152
         Top             =   5745
         Width           =   3225
      End
      Begin VB.CommandButton cmdProgress 
         Caption         =   "..."
         Height          =   315
         Left            =   2670
         TabIndex        =   148
         TabStop         =   0   'False
         Top             =   5265
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Frame fraMachineType 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ชนิดเครื่องจักรกล"
         Height          =   960
         Left            =   510
         TabIndex        =   140
         Top             =   3870
         Visible         =   0   'False
         Width           =   4545
         Begin VB.OptionButton optType1 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เครื่องจักรกลมีมิเตอร์"
            Height          =   255
            Left            =   315
            TabIndex        =   143
            Top             =   240
            Value           =   -1  'True
            Width           =   1815
         End
         Begin VB.OptionButton optType2 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เครื่องจักรกลขนาดเล็ก"
            Height          =   255
            Left            =   2325
            TabIndex        =   142
            Top             =   240
            Width           =   1935
         End
         Begin VB.OptionButton optType3 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ยานพาหนะ"
            Height          =   255
            Left            =   300
            TabIndex        =   141
            Top             =   585
            Width           =   1155
         End
      End
      Begin VB.ComboBox cboRepairType 
         Height          =   315
         Left            =   1995
         Style           =   2  'Dropdown List
         TabIndex        =   138
         Top             =   3435
         Visible         =   0   'False
         Width           =   3225
      End
      Begin VB.CommandButton cmdMachine 
         Caption         =   "..."
         Height          =   315
         Left            =   8100
         TabIndex        =   136
         TabStop         =   0   'False
         Top             =   3540
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   3105
         Style           =   1  'Graphical
         TabIndex        =   132
         TabStop         =   0   'False
         Top             =   3060
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3105
         Style           =   1  'Graphical
         TabIndex        =   130
         TabStop         =   0   'False
         Top             =   2700
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton cmdEqType 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2745
         TabIndex        =   125
         TabStop         =   0   'False
         Top             =   1920
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2715
         TabIndex        =   114
         TabStop         =   0   'False
         Top             =   315
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   0
         Left            =   1995
         Style           =   2  'Dropdown List
         TabIndex        =   113
         Top             =   1140
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   1
         ItemData        =   "frmEMSR001.frx":0000
         Left            =   1980
         List            =   "frmEMSR001.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   112
         Top             =   1500
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2715
         TabIndex        =   111
         TabStop         =   0   'False
         Top             =   705
         Visible         =   0   'False
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Index           =   0
         Left            =   1995
         TabIndex        =   116
         Top             =   330
         Visible         =   0   'False
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Index           =   1
         Left            =   1995
         TabIndex        =   117
         Top             =   735
         Visible         =   0   'False
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Index           =   0
         Left            =   3990
         TabIndex        =   123
         Top             =   1140
         Visible         =   0   'False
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Index           =   1
         Left            =   3990
         TabIndex        =   124
         Top             =   1530
         Visible         =   0   'False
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
      Begin EMS.SmartTextBox txtEqTypeDesc 
         Height          =   315
         Index           =   0
         Left            =   3165
         TabIndex        =   126
         Top             =   1920
         Visible         =   0   'False
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEqType 
         Height          =   315
         Index           =   0
         Left            =   1995
         TabIndex        =   127
         Top             =   1935
         Visible         =   0   'False
         Width           =   660
         _ExtentX        =   1164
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
      Begin EMS.SmartTextBox txtOrgDesc 
         Height          =   315
         Index           =   0
         Left            =   3135
         TabIndex        =   122
         Top             =   315
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtOrgDesc 
         Height          =   315
         Index           =   1
         Left            =   3150
         TabIndex        =   129
         Top             =   705
         Visible         =   0   'False
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1995
         TabIndex        =   131
         Top             =   2700
         Visible         =   0   'False
         Width           =   1080
         _ExtentX        =   1905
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
         Left            =   1995
         TabIndex        =   133
         Top             =   3075
         Visible         =   0   'False
         Width           =   1080
         _ExtentX        =   1905
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachine 
         Height          =   300
         Left            =   6795
         TabIndex        =   137
         Top             =   3555
         Visible         =   0   'False
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtUnit 
         Height          =   315
         Left            =   1995
         TabIndex        =   144
         Top             =   4860
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   50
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
      Begin EMS.SmartTextBox txtProgress 
         Height          =   315
         Left            =   1995
         TabIndex        =   149
         Top             =   5265
         Visible         =   0   'False
         Width           =   660
         _ExtentX        =   1164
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtProgressDesc 
         Height          =   315
         Left            =   3120
         TabIndex        =   150
         Top             =   5280
         Visible         =   0   'False
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtCompany 
         Height          =   315
         Left            =   1995
         TabIndex        =   154
         Top             =   6120
         Width           =   3210
         _ExtentX        =   5662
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
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1995
         TabIndex        =   157
         Top             =   6570
         Width           =   1260
         _ExtentX        =   2223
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   8190
         TabIndex        =   165
         Top             =   705
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtPartMakeName 
         Height          =   315
         Left            =   8190
         TabIndex        =   167
         Top             =   1110
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtMeter 
         Height          =   315
         Index           =   0
         Left            =   6780
         TabIndex        =   169
         Top             =   1515
         Visible         =   0   'False
         Width           =   960
         _ExtentX        =   1693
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
      Begin EMS.SmartTextBox txtMeter 
         Height          =   315
         Index           =   1
         Left            =   6780
         TabIndex        =   171
         Top             =   1905
         Visible         =   0   'False
         Width           =   960
         _ExtentX        =   1693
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
      Begin EMS.SmartTextBox txtEqMakeName 
         Height          =   315
         Left            =   7875
         TabIndex        =   174
         Top             =   2415
         Visible         =   0   'False
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEqMake 
         Height          =   315
         Left            =   6780
         TabIndex        =   175
         Top             =   2430
         Visible         =   0   'False
         Width           =   660
         _ExtentX        =   1164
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
      Begin EMS.SmartTextBox txtPart 
         Height          =   315
         Left            =   6780
         TabIndex        =   181
         Top             =   720
         Visible         =   0   'False
         Width           =   960
         _ExtentX        =   1693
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
      Begin EMS.SmartTextBox txtPartMake 
         Height          =   315
         Left            =   6765
         TabIndex        =   182
         Top             =   1110
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtEqType 
         Height          =   315
         Index           =   1
         Left            =   1995
         TabIndex        =   191
         Top             =   2310
         Visible         =   0   'False
         Width           =   660
         _ExtentX        =   1164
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
      Begin EMS.SmartTextBox txtEqTypeDesc 
         Height          =   315
         Index           =   1
         Left            =   3165
         TabIndex        =   190
         Top             =   2295
         Visible         =   0   'False
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskDOH 
         Height          =   300
         Index           =   1
         Left            =   1980
         TabIndex        =   200
         Top             =   7350
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEqModelName 
         Height          =   315
         Left            =   3045
         TabIndex        =   202
         TabStop         =   0   'False
         Top             =   7740
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEqModelCode 
         Height          =   315
         Left            =   1980
         TabIndex        =   204
         Top             =   7740
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtEqSystemName 
         Height          =   315
         Left            =   3060
         TabIndex        =   208
         TabStop         =   0   'False
         Top             =   8100
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEqSystemCode 
         Height          =   315
         Left            =   1995
         TabIndex        =   209
         Top             =   8100
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   7500
         TabIndex        =   214
         Top             =   5730
         Visible         =   0   'False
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
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         Height          =   195
         Left            =   5730
         TabIndex        =   213
         Top             =   5760
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblPlanRepairEqStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "สถานะ"
         Height          =   195
         Left            =   5730
         TabIndex        =   212
         Top             =   5400
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblEqSystem 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสระบบ"
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   240
         TabIndex        =   210
         Top             =   8145
         Width           =   1635
      End
      Begin VB.Label lblEqModel 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รุ่น"
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   225
         TabIndex        =   205
         Top             =   7785
         Width           =   1635
      End
      Begin VB.Label lblDOH 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   225
         TabIndex        =   201
         Top             =   7350
         Width           =   1635
      End
      Begin VB.Label lblComponent 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภท Component ที่เปลียน"
         Height          =   405
         Left            =   5730
         TabIndex        =   194
         Top             =   4905
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblEqType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Index           =   1
         Left            =   195
         TabIndex        =   188
         Top             =   2370
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblServiceCar 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รถบริการ"
         Height          =   255
         Left            =   5010
         TabIndex        =   180
         Top             =   3180
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblServiceType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทการให้บริการ"
         Height          =   255
         Left            =   5010
         TabIndex        =   178
         Top             =   2820
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblEqMake 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสยี่ห้อเครื่องจักรกล"
         Height          =   255
         Left            =   5100
         TabIndex        =   176
         Top             =   2460
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblMeter 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Index           =   1
         Left            =   6225
         TabIndex        =   172
         Top             =   1905
         Visible         =   0   'False
         Width           =   540
      End
      Begin VB.Label lblMeter 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "มิเตอร์ที่เข้าซ่อม จาก"
         Height          =   255
         Index           =   0
         Left            =   5100
         TabIndex        =   170
         Top             =   1710
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblPartMake 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อพัสดุ"
         Height          =   255
         Left            =   5085
         TabIndex        =   168
         Top             =   1155
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblPart 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         Height          =   255
         Left            =   5100
         TabIndex        =   164
         Top             =   735
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblJobType 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการใช้งาน"
         Height          =   255
         Left            =   5055
         TabIndex        =   162
         Top             =   360
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblFlagOwner 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "เก็บต้นสังกัด"
         Height          =   255
         Left            =   225
         TabIndex        =   160
         Top             =   6975
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblDocNO 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่(พ.6-01)"
         Height          =   255
         Left            =   225
         TabIndex        =   158
         Top             =   6585
         Width           =   1635
      End
      Begin VB.Label lblCompany 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เอกชนผู้ซ่อม"
         Height          =   255
         Left            =   225
         TabIndex        =   155
         Top             =   6165
         Width           =   1635
      End
      Begin VB.Label lblServicePrivateType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทการจ้าง"
         Height          =   255
         Left            =   225
         TabIndex        =   153
         Top             =   5760
         Width           =   1635
      End
      Begin VB.Label lblProgress 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสความก้าวหน้า"
         Height          =   255
         Left            =   225
         TabIndex        =   151
         Top             =   5295
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblMskMachine 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   255
         Left            =   4995
         TabIndex        =   147
         Top             =   3570
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblDeadline 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ระยะที่ใกล้ครบกำหนด"
         Height          =   255
         Left            =   225
         TabIndex        =   146
         Top             =   4890
         Width           =   1635
      End
      Begin VB.Label lblUnit 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ช.ม."
         Height          =   195
         Left            =   2760
         TabIndex        =   145
         Top             =   4905
         Width           =   300
      End
      Begin VB.Label lblRepairType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทการซ่อม"
         Height          =   255
         Left            =   195
         TabIndex        =   139
         Top             =   3450
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblMskDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Index           =   1
         Left            =   165
         TabIndex        =   135
         Top             =   3105
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblMskDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "วันที่ พ.6-01  จาก "
         Height          =   255
         Index           =   0
         Left            =   195
         TabIndex        =   134
         Top             =   2730
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblEqType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภท เครื่องจักรกล"
         Height          =   480
         Index           =   0
         Left            =   195
         TabIndex        =   128
         Top             =   1875
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน จาก"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   0
         Left            =   195
         TabIndex        =   109
         Top             =   360
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.ศ."
         Height          =   255
         Index           =   0
         Left            =   3450
         TabIndex        =   115
         Top             =   1170
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน จาก"
         Height          =   255
         Index           =   0
         Left            =   270
         TabIndex        =   121
         Top             =   750
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   1
         Left            =   195
         TabIndex        =   120
         Top             =   1515
         Visible         =   0   'False
         Width           =   1635
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.ศ."
         Height          =   255
         Index           =   1
         Left            =   3465
         TabIndex        =   119
         Top             =   1560
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   1
         Left            =   30
         TabIndex        =   118
         Top             =   1080
         Visible         =   0   'False
         Width           =   1635
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "505"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4125
      Index           =   1
      Left            =   11940
      TabIndex        =   18
      Top             =   1830
      Width           =   4965
      Begin VB.Frame fraOpt501 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แบ่งตาม"
         Height          =   960
         Left            =   210
         TabIndex        =   37
         Top             =   360
         Width           =   4545
         Begin VB.OptionButton OptType 
            BackColor       =   &H00C0FFFF&
            Caption         =   "หน่วยงาน"
            Height          =   315
            Index           =   0
            Left            =   585
            TabIndex        =   39
            Top             =   405
            Value           =   -1  'True
            Width           =   1260
         End
         Begin VB.OptionButton OptType 
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่องจักรกล"
            Height          =   315
            Index           =   1
            Left            =   2160
            TabIndex        =   38
            Top             =   405
            Width           =   2160
         End
      End
      Begin VB.CommandButton cmdFindOrg_505 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2430
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   1920
         Width           =   350
      End
      Begin VB.CommandButton cmdFindOrg_505 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2430
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   2340
         Width           =   350
      End
      Begin VB.CommandButton cmdEqType_505 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2430
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   3285
         Width           =   350
      End
      Begin VB.CommandButton cmdEqType_505 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2430
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   2820
         Width           =   350
      End
      Begin EMS.SmartTextBox txtYear_505 
         Height          =   315
         Left            =   1725
         TabIndex        =   19
         Top             =   1500
         Width           =   660
         _ExtentX        =   1164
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
      Begin EMS.SmartTextBox txtEqTypeDesc_505 
         Height          =   315
         Index           =   0
         Left            =   2820
         TabIndex        =   22
         Top             =   2820
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEqType_505 
         Height          =   315
         Index           =   0
         Left            =   1725
         TabIndex        =   23
         Top             =   2820
         Width           =   660
         _ExtentX        =   1164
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtEqTypeDesc_505 
         Height          =   315
         Index           =   1
         Left            =   2820
         TabIndex        =   24
         Top             =   3285
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEqType_505 
         Height          =   315
         Index           =   1
         Left            =   1725
         TabIndex        =   25
         Top             =   3285
         Width           =   660
         _ExtentX        =   1164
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtOrgDesc_505 
         Height          =   315
         Index           =   1
         Left            =   2820
         TabIndex        =   29
         Top             =   2340
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtOrgDesc_505 
         Height          =   315
         Index           =   0
         Left            =   2820
         TabIndex        =   30
         Top             =   1920
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskOrg_505 
         Height          =   285
         Index           =   0
         Left            =   1725
         TabIndex        =   33
         Top             =   1920
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_505 
         Height          =   285
         Index           =   1
         Left            =   1725
         TabIndex        =   34
         Top             =   2340
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label36 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   600
         TabIndex        =   36
         Top             =   2385
         Width           =   915
      End
      Begin VB.Label lblOrgFrom 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   60
         TabIndex        =   35
         Top             =   1860
         Width           =   1605
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   450
         TabIndex        =   28
         Top             =   3300
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
         Height          =   405
         Left            =   375
         TabIndex        =   27
         Top             =   2775
         Width           =   1290
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   345
         TabIndex        =   26
         Top             =   1530
         Width           =   1320
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "503"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4215
      Index           =   5
      Left            =   11820
      TabIndex        =   73
      Top             =   1440
      Width           =   4965
      Begin VB.ComboBox cboType_503 
         Height          =   315
         Left            =   1710
         Style           =   2  'Dropdown List
         TabIndex        =   86
         Top             =   3840
         Width           =   2415
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แบ่งตาม"
         Height          =   960
         Left            =   180
         TabIndex        =   74
         Top             =   360
         Width           =   4545
         Begin VB.OptionButton OptType_503 
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่องจักรกล"
            Height          =   315
            Index           =   1
            Left            =   2160
            TabIndex        =   76
            Top             =   405
            Width           =   2160
         End
         Begin VB.OptionButton OptType_503 
            BackColor       =   &H00C0FFFF&
            Caption         =   "หน่วยงาน"
            Height          =   315
            Index           =   0
            Left            =   585
            TabIndex        =   75
            Top             =   405
            Value           =   -1  'True
            Width           =   1260
         End
      End
      Begin VB.CommandButton cmdEqType_503 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2430
         TabIndex        =   80
         TabStop         =   0   'False
         Top             =   2910
         Width           =   350
      End
      Begin VB.CommandButton cmdEqType_503 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2430
         TabIndex        =   79
         TabStop         =   0   'False
         Top             =   3375
         Width           =   350
      End
      Begin VB.CommandButton cmdFindOrg_503 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2430
         TabIndex        =   78
         TabStop         =   0   'False
         Top             =   2460
         Width           =   350
      End
      Begin VB.CommandButton cmdFindOrg_503 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2430
         TabIndex        =   77
         TabStop         =   0   'False
         Top             =   2010
         Width           =   350
      End
      Begin EMS.SmartTextBox txtYear_503 
         Height          =   315
         Left            =   1725
         TabIndex        =   81
         Top             =   1620
         Width           =   660
         _ExtentX        =   1164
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
      Begin EMS.SmartTextBox txtEqTypeDesc_503 
         Height          =   315
         Index           =   0
         Left            =   2820
         TabIndex        =   82
         Top             =   2910
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEqType_503 
         Height          =   315
         Index           =   0
         Left            =   1725
         TabIndex        =   83
         Top             =   2940
         Width           =   660
         _ExtentX        =   1164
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtEqTypeDesc_503 
         Height          =   315
         Index           =   1
         Left            =   2820
         TabIndex        =   84
         Top             =   3375
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEqType_503 
         Height          =   315
         Index           =   1
         Left            =   1725
         TabIndex        =   85
         Top             =   3375
         Width           =   660
         _ExtentX        =   1164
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtOrgDesc_503 
         Height          =   315
         Index           =   1
         Left            =   2820
         TabIndex        =   87
         Top             =   2460
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtOrgDesc_503 
         Height          =   315
         Index           =   0
         Left            =   2820
         TabIndex        =   88
         Top             =   2010
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskOrg_503 
         Height          =   315
         Index           =   0
         Left            =   1725
         TabIndex        =   89
         Top             =   2040
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_503 
         Height          =   315
         Index           =   1
         Left            =   1725
         TabIndex        =   90
         Top             =   2460
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label25 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทการซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   480
         TabIndex        =   184
         Top             =   3840
         Width           =   1215
      End
      Begin VB.Label Label22 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   345
         TabIndex        =   95
         Top             =   1650
         Width           =   1320
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
         Height          =   405
         Left            =   375
         TabIndex        =   94
         Top             =   2895
         Width           =   1290
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   510
         TabIndex        =   93
         Top             =   3420
         Width           =   1215
      End
      Begin VB.Label lblOrgFrom_503 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   60
         TabIndex        =   92
         Top             =   1995
         Width           =   1605
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   720
         TabIndex        =   91
         Top             =   2505
         Width           =   915
      End
   End
   Begin VB.Frame fraPrint 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   645
      Left            =   6270
      TabIndex        =   9
      Top             =   6435
      Width           =   5265
      Begin VB.CommandButton cmdPrintNotPreview 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   120
         TabIndex        =   206
         Top             =   150
         Width           =   1590
      End
      Begin VB.CommandButton cmdEnd 
         Caption         =   "กลับเมนูก่อนหน้า"
         Height          =   375
         Left            =   3720
         TabIndex        =   2
         Top             =   150
         Width           =   1410
      End
      Begin VB.CommandButton CmdPrint 
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   375
         Left            =   1920
         TabIndex        =   1
         Top             =   150
         Width           =   1590
      End
   End
   Begin VB.Frame fraFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   645
      Left            =   195
      TabIndex        =   6
      Top             =   6435
      Width           =   6105
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1215
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   180
         Width           =   4065
         _ExtentX        =   7170
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   135
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   225
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   5370
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   165
         Width           =   375
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "502"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4215
      Index           =   6
      Left            =   11940
      TabIndex        =   96
      Top             =   930
      Width           =   4965
      Begin VB.CommandButton cmdFindOrg_502 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   98
         TabStop         =   0   'False
         Top             =   1770
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg_502 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   97
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgDesc_502 
         Height          =   315
         Index           =   1
         Left            =   2820
         TabIndex        =   99
         Top             =   1770
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtOrgDesc_502 
         Height          =   315
         Index           =   0
         Left            =   2820
         TabIndex        =   100
         Top             =   1245
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtYear_502 
         Height          =   315
         Left            =   1710
         TabIndex        =   101
         Top             =   780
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
      Begin MSMask.MaskEdBox mskOrg_502 
         Height          =   315
         Index           =   0
         Left            =   1710
         TabIndex        =   102
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_502 
         Height          =   315
         Index           =   1
         Left            =   1710
         TabIndex        =   103
         Top             =   1770
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   405
         TabIndex        =   106
         Top             =   1815
         Width           =   1215
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   345
         TabIndex        =   105
         Top             =   1200
         Width           =   1275
      End
      Begin VB.Label Label19 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   300
         TabIndex        =   104
         Top             =   810
         Width           =   1320
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "501"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2745
      Index           =   0
      Left            =   11730
      TabIndex        =   10
      Top             =   480
      Width           =   5475
      Begin EMS.SmartTextBox txtYear_501 
         Height          =   315
         Left            =   1440
         TabIndex        =   185
         Top             =   780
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
      Begin VB.CommandButton cmdEq_Type 
         Caption         =   "..."
         Height          =   330
         Index           =   0
         Left            =   2160
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin VB.CommandButton cmdEq_Type 
         Caption         =   "..."
         Height          =   330
         Index           =   1
         Left            =   2160
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1770
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDescEq_Type_501 
         Height          =   315
         Index           =   0
         Left            =   2640
         TabIndex        =   13
         Top             =   1245
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEq_Type_501 
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   186
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtDescEq_Type_501 
         Height          =   315
         Index           =   1
         Left            =   2640
         TabIndex        =   14
         Top             =   1800
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEq_Type_501 
         Height          =   315
         Index           =   1
         Left            =   1440
         TabIndex        =   187
         Top             =   1770
         Width           =   660
         _ExtentX        =   1164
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label4 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   90
         TabIndex        =   17
         Top             =   810
         Width           =   1320
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
         Height          =   405
         Left            =   120
         TabIndex        =   16
         Top             =   1200
         Width           =   1290
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   210
         TabIndex        =   15
         Top             =   1815
         Width           =   1215
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายงาน"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6450
      Left            =   180
      TabIndex        =   3
      Top             =   30
      Width           =   11295
      Begin VB.Frame fraCaption 
         BackColor       =   &H00FFFFFF&
         Height          =   975
         Left            =   6180
         TabIndex        =   107
         Top             =   180
         Width           =   5025
         Begin VB.TextBox txtReportName 
            BorderStyle     =   0  'None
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
            Height          =   735
            Left            =   120
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            TabIndex        =   108
            TabStop         =   0   'False
            Top             =   180
            Width           =   4785
         End
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทออกรายงาน"
         Height          =   5175
         Left            =   6180
         TabIndex        =   4
         Top             =   1200
         Visible         =   0   'False
         Width           =   4995
      End
      Begin MSComctlLib.TreeView TreeReport 
         Height          =   6075
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   10716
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
End
Attribute VB_Name = "frmEMSR001"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSR001"
Private Const SCREEN_ID = "EMSR001"
Private Const TITLE_NAME = "รายงาน"

Private Const CONST_FRA_REPORT_NAME_TOP = 150
Private Const CONST_FRA_REPORT_NAME_LEFT = 6180
Private Const CONST_FRA_REPORT_NAME_WIDTH = 5025
Private Const CONST_FRA_REPORT_NAME_HEIGHT = 975

Private Const CONST_FRA_MAIN_TOP = 0
Private Const CONST_FRA_MAIN_LEFT = 180
Private Const CONST_FRA_MAIN_WIDTH = 11295
Private Const CONST_FRA_MAIN_HEIGHT = 6450

Private Const CONST_TREE_TOP = 240
Private Const CONST_TREE_LEFT = 120
Private Const CONST_TREE_WIDTH = 6015
Private Const CONST_TREE_HEIGHT = 6075

Private Const CONST_FRA_CONDITION_TOP = 1140
Private Const CONST_FRA_CONDITION_LEFT = 6390
Private Const CONST_FRA_CONDITION_WIDTH = 4995
Private Const CONST_FRA_CONDITION_HEIGHT = 5175

Private Const CONST_FRA_FILE_TOP = 6435
Private Const CONST_FRA_FILE_LEFT = 195
Private Const CONST_FRA_FILE_WIDTH = 6105
Private Const CONST_FRA_FILE_HEIGHT = 645

Private Const CONST_FRA_PRINT_TOP = 6435
Private Const CONST_FRA_PRINT_LEFT = 6300
Private Const CONST_FRA_PRINT_WIDTH = 5175
Private Const CONST_FRA_PRINT_HEIGHT = 645

Private Const CONST_CTRL_TOP = 500
Private Const CONST_CTRL_LEFT = 10

Private Type RepairType
   RepairTypeID As String
   RepairTypeCode As String
   RepairTypeName As String
End Type

Private mEqMakeCode As String
Private mEqMakeName As String

Private mEqModelCode As String
Private mClsReport As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private COUNT_REP   As Long

Private Const CONST_SP_ID_VOL1 = 1     '**** เครื่องจักรกลมีมิเตอร์
Private Const CONST_SP_ID_VOL2 = 2     '**** เครื่องจักรกลขนาดเล็ก
Private Const CONST_SP_ID_VOL3 = 3     '**** ยานพาหนะ

Private mStrFlagForJob() As String
Private mStrFlagOwner() As String
Private mStrFlagForTrans() As String
Private mStrServicePrivateType() As String
Private mStrFlagServiceType() As String
Private mStrServiceCarID() As String
Private mStrComponent() As String
Private mStrRepairType() As RepairType
Private mStrPlanRepairEq() As String

Private Const CONST_COL_COUNT = 24
Private Const CONST_PART_TYPE_NAME = 0
Private Const CONST_MAKE_CODE = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_MAKE_NAME = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_PART_MODEL = 5
Private Const CONST_UNIT_SHORT_NAME = 6
Private Const CONST_CREATE_ORG_NAME = 7
Private Const CONST_OK = 8
Private Const CONST_PART_TYPE_ID = 9
Private Const CONST_PART_TYPE_CODE = 10
Private Const CONST_UNIT_ID = 11
Private Const CONST_UNIT_CODE = 12
Private Const CONST_MAKE_ID = 13
Private Const CONST_PART_SIZE = 14
Private Const CONST_REMARK = 15
Private Const CONST_STATUS = 16
Private Const CONST_CREATE_ORG_ID = 17
Private Const CONST_CREATE_ORG_CODE = 18
Private Const CONST_CREATE_USER = 19
Private Const CONST_CREATE_DATE = 20
Private Const CONST_UPDATE_USER = 21
Private Const CONST_UPDATE_DATE = 22
Private Const CONST_PART_ID = 23
Private mMakeID As String
Private mPartID As String

Private mTabIndex As Long
Private mCurY As Double
Private mCurX As Double
Private mStartX As Double
Private mStartY As Double
Private ValidateEqMakeCodeFlag As Boolean

Private Const CONST_COLOR_BLUE = "&H00FF0000"
Private Const CONST_COLOR_BLACK = "&H00000000"

Private mPermission() As Type_Permission
Private mScreenNo As String

Private Const CONST_CHECK_BOX_FALSE = "0"
Private Const CONST_CHECK_BOX_TRUE = "1"

Private blnIsFocusFrom As Boolean

Private Sub cboMonth_Click(index As Integer)
On Error GoTo ErrHandle

   If Not index = 1 Then GoTo BEFORE_EXIT

   If (cboMonth(1).listindex = 0) Then
         txtYear(1).Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboServiceType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If cboServiceType.listindex <> -1 Then
      If mStrFlagServiceType(cboServiceType.listindex) = SEVICE_TYPE_CAR_FLAG Then
         lblServiceCar.Visible = True
         cboServiceCar.Visible = True
      Else
         lblServiceCar.Visible = False
         cboServiceCar.Visible = False
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboServiceType_Click")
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

If chkToFile.value = CHK_TRUE Then
   cmdToFile.Enabled = True
   txtToFile.Locked = False
   txtToFile.Text = gAppPathReport & fraReportCondition.tag & ".csv"
Else
   txtToFile.Locked = True
   cmdToFile.Enabled = False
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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    Call ClickCalendar(mskDate(index))
    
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

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
Dim sDocType As String
Dim sRetDocNo As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case fraReportCondition.tag
   Case "EMSR401"
      sDocType = "P601"
   Case "EMSR302"
      sDocType = "P104"
   End Select
   
   If Not SelectDOC(sDocType, sRetDocNo) Then GoTo BEFORE_EXIT
   If Len(sRetDocNo) > 0 Then
      txtDocNo.Text = sRetDocNo
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDOH_Click(index As Integer)
On Error GoTo ErrHandle
Dim sRetDohNo As String
Dim sRetDohID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not SelectDOH(sRetDohNo, sRetDohID) Then
      GoTo BEFORE_EXIT
   End If
   If Len(sRetDohNo) > 0 Then
      mskDOH(index).Text = sRetDohNo
      mskDOH(index).tag = sRetDohID
      Me.Enabled = True
      If mskDOH(index).Enabled Then
         mskDOH(index).SetFocus
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDOH_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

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



Private Sub ShowPopUpMakeCode(ByVal pRetMakeCode As String, ByVal pRetMakeName As String, ByVal pRetMakeId As String)
On Error GoTo ErrHandle
Dim frm As frmEMSS851
Dim pClsMake As clsMake

   Set frm = New frmEMSS851
   Set pClsMake = New clsMake
   
   Set frm.ColClsMake = pClsMake
   frm.show vbModal
   If frm.gConfirm Then
      pRetMakeCode = frm.gClsMake.MakeCode
      pRetMakeName = frm.gClsMake.MakeName
      pRetMakeId = frm.gClsMake.MakeID
   End If
   Unload frm


BEFORE_EXIT:
   If Not pClsMake Is Nothing Then Set pClsMake = Nothing
   Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not pClsMake Is Nothing Then Set pClsMake = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMakeCode")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpMakeCode", gErrhandler.LastErrMsg
End Sub


Private Sub ShowPopUpMachineType(txtTypeCode As SmartTextBox, txtDescType As SmartTextBox)
On Error GoTo ErrHandle

Dim frm As frmEMSS814 'ค้นรหัสประเภท
Set frm = New frmEMSS814
frm.gCase = gConstCaseTYPE_MACHINE
frm.gSCREEN_ID = "EMSS814"
frm.gTITLE_NAME = "ค้นหารหัสประเภทเครื่องจักรกล"
Load frm
If frm.gLoadForm Then
   frm.show vbModal
   If frm.gConfirm Then
      txtTypeCode.Text = frm.gEQ_TYPE_CODE
      txtDescType.Text = frm.gEQ_TYPE_NAME
   End If
End If
Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub


Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtDesc As SmartTextBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gAMPHUR_LEVEL = FLAG_N
frm.gCase = gConstCaseE8
frm.gStatus = FLAG_Y
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gOrg_ID
   txtDesc.Text = frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.Enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub


Private Sub cmdEQ_Type_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_Type_501(index), txtDescEq_Type_501(index))
mLock.UnlockUI
If txtEq_Type_501(index).Enabled Then txtEq_Type_501(index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type806_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdEq_Type509_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_Type_509(index), txtDescEq_Type_509(index))
mLock.UnlockUI
If txtEq_Type_509(index).Enabled Then txtEq_Type_509(index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type509_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ShowPopupEquipMake(pRetEqMakeCode As String, pRetEqMakeName As String) As Boolean
On Error GoTo ErrHandle

   Dim frm As frmEMSS850
   
   ShowPopupEquipMake = False
   
   Set frm = New frmEMSS850
   frm.gSCREEN_ID = "EMSS850"
   frm.gTITLE_NAME = "ค้นหารหัสยี่ห้อ"
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      pRetEqMakeCode = frm.gBrandId
      pRetEqMakeName = frm.gBrandName
   End If
   
   ShowPopupEquipMake = True
   

BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopupEquipMake")
   err.Raise gErrhandler.LastErrNo, "ShowPopupEquipMake", gErrhandler.LastErrMsg
End Function


Private Sub cmdEqMake_Click()
On Error GoTo ErrHandle
Dim sRetEqMake As String
Dim sRetEQMakeName As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopupEquipMake(sRetEqMake, sRetEQMakeName)
   
   If Len(sRetEqMake) > 0 And Len(sRetEQMakeName) > 0 Then
      txtEqMake.Text = sRetEqMake
      txtEqMakeName.Text = sRetEQMakeName
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqModel_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS135
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateEqMakeCode Then GoTo BEFORE_EXIT
   Set frm = New frmEMSS135
   frm.gOPTION_STATUS = True
   frm.EQ_MAKE_CODE = txtEqMake.Text
   frm.EQ_MAKE_NAME = txtEqMakeName.Text

   'Frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.show vbModal
      If Not frm.SelectCancel Then
         txtEqModelCode.Text = frm.EQ_MODEL_CODE
         txtEqModelName.Text = frm.EQ_MODEL_NAME
         mEqModelCode = frm.EQ_MODEL_CODE
'         mEqMakeCode = Frm.gBrandId
'         mEqMakeCode = Frm.gEQ_MAKE_CODE
      End If
   End If
   'mLock.UnlockUI: If txtRentGroupCodeTo.enabled Then txtRentGroupToName.SetFocus
   mLock.UnlockUI: If txtEqMake.Enabled Then txtEqMake.SetFocus
   Unload frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqMakeCode() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqMakeCodeFlag = False

   If Not Validate_Engid(txtEqMake.Text, lblEqMake.Caption) Then
      mLock.UnlockUI: If txtEqMake.Enabled Then txtEqMake.SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateEqMakeCodeFlag = True
   ValidateEqMakeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqMakeCode")
   err.Raise gErrhandler.LastErrNo, "ValidateEqMakeCode", gErrhandler.LastErrMsg
End Function

Public Function Validate_Engid(ByRef ENG_ID As String, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle

   Validate_Engid = False

   
   If Trim$(ENG_ID) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(ENG_ID) Or Len(Trim$(ENG_ID)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   Validate_Engid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Engid")
   err.Raise gErrhandler.LastErrNo, "Validate_Engid", gErrhandler.LastErrMsg
End Function

Private Sub cmdEqSystem_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS411s
   Set frm = New frmEMSS411s
   
   frm.EQ_SYSTEM_LEVEL = "1"
   frm.show vbModal
   
   If GetLenght(frm.EQ_ID) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtEqSystemCode.tag = frm.EQ_ID
   txtEqSystemCode.Text = frm.EQ_Code
   txtEqSystemName.Text = frm.EQ_Name
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqSystem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrintNotPreview_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim errcode As Long
   If cmdPrintNotPreview.value = False Then Exit Sub
   cmdPrintNotPreview.value = False
   
'#############  validate report  ################
   If Not Validate_Data Then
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
  Call AddParameter
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   
'#############  save file ################
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
'#############  Preview report  ################
   If Not mClsReport.Previews(errcode) Then
      GoTo BEFORE_EXIT
   End If
   
   
   Set frmPrintDialog.vsPrinterObject = frmPreview.mSVSP.VSPrinterObj
   mLock.UnlockUI
   frmPrintDialog.show vbModal
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintNotPreview_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqModelCode_Change()
On Error GoTo ErrHandle

   txtEqModelName.Text = ""
   mEqModelCode = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqModelCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqModelCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtEqMake.Text) = "" Then GoTo BEFORE_EXIT
      If Trim$(txtEqModelCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqModel Then GoTo BEFORE_EXIT
      mEqMakeCode = Trim$(txtEqMake.Text)
      mEqMakeName = Trim$(txtEqMakeName.Text)
      mEqModelCode = Trim$(txtEqModelCode.Text)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqModelCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateEqModel() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqModel = False

   If Trim$(txtEqMake.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqMake.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqMake.Enabled Then txtEqMake.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEqMake.Text)) < 3 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblEqMake.Caption, "ข้อมูลต้องมี 3 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqMake.Enabled Then txtEqMake.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtEqModelCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqModel.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqModelCode.Enabled Then txtEqModelCode.SetFocus
      GoTo BEFORE_EXIT
   End If

'   If Len(Trim$(txtEqModelCode.Text)) < 5 Then
'      Call GetResMsg(0, GetMsg(No_Data_Match, lblEqModel.Caption, "ข้อมูลต้องมี 5 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI: If txtEqModelCode.enabled Then txtEqModelCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If Not GetDataEqModelCode(Trim$(txtEqMake.Text), Trim$(txtEqModelCode.Text), sEngName) Then
      Call GetResMsg(0, GetMsg(No_Data_Found, lblEqModel.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqModelCode.Enabled Then txtEqModelCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   txtEqModelName.Text = sEngName

   ValidateEqModel = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqModel")
   err.Raise gErrhandler.LastErrNo, "ValidateEqModel", gErrhandler.LastErrMsg
End Function

' ************************** EQ_MODEL_CODE **************************
Private Function GetDataEqModelCode(ByRef sEqMakeCode As String, ByRef sEqModelCode As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pEqMakeCode As String
   Dim pEqModelCode As String

   GetDataEqModelCode = False

   pEqMakeCode = Trim$(sEqMakeCode)
   pEqModelCode = Trim$(sEqModelCode)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", pEqMakeCode) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE_LIKE", pEqMakeCode) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_CODE", pEqModelCode) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_NAME", sName) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_NAME]", vbCritical, "Error"): GoTo BEFORE_EXIT

'   If Trim$(sCode) <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_CODE", sCode) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_CODE]", vbCritical, "Error"): GoTo BEFORE_EXIT
'   End If
'
'   If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_NAME_LIKE", sName_Like) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_NAME]", vbCritical, "Error"): GoTo BEFORE_EXIT
'   If Trim$(sName) <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_NAME", sName) Then Call MsgBox("SASD AddVar Fail [EQ_MODEL_NAME]", vbCritical, "Error"): GoTo BEFORE_EXIT
'   End If


   ' Call Service
   If Not CallService(gSASc, "E1_GetEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   '  Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sName = gSASc.SASDGetValue(rcode, "EQ_MODEL_NAME")

   GetDataEqModelCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataEqModelCode")
   err.Raise gErrhandler.LastErrNo, "GetDataEqModelCode", gErrhandler.LastErrMsg
End Function

Private Function GetEqSystem(ByVal EqSystemCode As String, ByRef EqSystemID As String, ByRef EqSystemName As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   GetEqSystem = False
   
   strServiceName = "E4_GetEquipSystem"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_CODE", Trim$(EqSystemCode)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If SASDGetValue(gSASc, lngSout, "EQ_SYSTEM_LEVEL") = "2" Then
      MsgBox GetMsg(No_Data_Match, "รหัสระบบ", "ต้องเป็นรหัสระบบหลัก"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT:
   End If
   
   EqSystemID = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_ID")
   EqSystemName = gSASc.SASDGetValue(lngSout, "EQ_SYSTEM_NAME")
   
   GetEqSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEqSystem")
   err.Raise gErrhandler.LastErrNo, "GetEqSystem", gErrhandler.LastErrMsg
End Function

Private Sub cmdEqType_503_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEqType_503(index), txtEqTypeDesc_503(index))
mLock.UnlockUI
If txtEqType_503(index).Enabled Then txtEqType_503(index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_503_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqType_505_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEqType_505(index), txtEqTypeDesc_505(index))
mLock.UnlockUI
If txtEqType_505(index).Enabled Then txtEqType_505(index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_505_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqType_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpMachineType(txtEqType(index), txtEqTypeDesc(index))
   mLock.UnlockUI
   If txtEqType(index).Enabled Then txtEqType(index).SetFocus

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



























Private Sub cmdFindOrg_502_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_502(index), txtOrgDesc_502(index))
mLock.UnlockUI
If mskOrg_502(index).Enabled Then mskOrg_502(index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_502_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_503_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_503(index), txtOrgDesc_503(index))
mLock.UnlockUI
If mskOrg_503(index).Enabled Then mskOrg_503(index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_503_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_505_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_505(index), txtOrgDesc_505(index))
mLock.UnlockUI
If mskOrg_505(index).Enabled Then mskOrg_505(index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_505_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_507_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_507(index), txtOrgDesc_507(index))
mLock.UnlockUI
If mskOrg_507(index).Enabled Then mskOrg_507(index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_507_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_510_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_510(index), txtOrgDesc_510(index))
mLock.UnlockUI
If mskOrg_510(index).Enabled Then mskOrg_510(index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_510_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function SelectProgressRepair(ByRef pRetRepairCode As String, ByRef pRetRepairName As String) As Boolean
On Error GoTo ErrHandle

   SelectProgressRepair = False
   

   frmEMSS416s.show vbModal
   If frmEMSS416s.bSelect Then
      pRetRepairCode = frmEMSS416s.Prog_Repair_Code
      pRetRepairName = frmEMSS416s.Prog_Repair_Name
   End If
   Unload frmEMSS416s
   
   SelectProgressRepair = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectProgressRepair")
   err.Raise gErrhandler.LastErrNo, "SelectProgressRepair", gErrhandler.LastErrMsg
End Function

Private Function SelectDOH(ByRef pRetDOHNo As String, pRetDOHID As String) As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS_301
   SelectDOH = False

   Dim strNo As String
   Set frm = New frmEMSS_301
   
   frm.OwnerOrg = False
   frm.gFromSrh = True
   frm.SearchEqStatus = "Y"
   frm.show vbModal
   
   If frm.gConfirm Then
   
      strNo = Format_Machine(frm.gDOH_NO, False)
      If Len(strNo) = 8 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.Gov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.Gov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      ElseIf Len(strNo) = 9 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.NonGov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.NonGov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      End If
      
      pRetDOHNo = frm.gDOH_NO
      pRetDOHID = frm.gDOH_ID

          
   End If
   

   SelectDOH = True

BEFORE_EXIT:
   Unload frm
   Set frm = Nothing

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function


Private Sub cmdFindOrg_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpOrg_Addresss(mskORG(index), txtOrgDesc(index))
   mLock.UnlockUI
   If mskORG(index).Enabled Then mskORG(index).SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMachine_Click()
On Error GoTo ErrHandle
Dim sRetDohNo As String
Dim sRetDohID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not SelectDOH(sRetDohNo, sRetDohID) Then
      GoTo BEFORE_EXIT
   End If
   If Len(sRetDohNo) > 0 Then
      MskMachine.Text = sRetDohNo
      MskMachine.tag = sRetDohID
      Me.Enabled = True
      If MskMachine.Enabled Then
         MskMachine.SetFocus
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachine_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function SelectDOC(ByVal pDocNoType As String, pRetDocNo As String) As Boolean
On Error GoTo ErrHandle
Dim frm As Form


   SelectDOC = False

   Select Case pDocNoType
   Case "P104"
      Set frm = New frmEMSS333s
      gFlagForJob = "A"
      frm.show vbModal
      If frm.gConfirm Then
         pRetDocNo = frm.DOC_NO
      End If
      

   Case "P601"
      Set frm = New frmEMSS421s
      frm.Doc_Status = ""
      frm.show vbModal
      If frm.gConfirm Then
         pRetDocNo = frm.DOC_NO
      End If
      
   End Select
   
   

   SelectDOC = True

BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOC")
   err.Raise gErrhandler.LastErrNo, "SelectDOC", gErrhandler.LastErrMsg
End Function






















Private Sub ShowPopUpPartCode(ByRef pRetPartId As String, ByRef pRetPartCode As String, ByRef pRetPartName As String, ByRef pRetMakeId As String, ByRef pRetMakeCode As String, ByRef pRetMakeName As String)
On Error GoTo ErrHandle
Dim pClsPart As clsPart
Dim frm As frmEMSS831

   Set frm = New frmEMSS831
   Set pClsPart = New clsPart
   
   Set frm.ColClsPart = pClsPart
   frm.gMakeCode = Trim$(txtPartMake.Text)
   frm.gFromSearchOrReport = True
   frm.show vbModal
   If frm.gConfirm Then
      pRetMakeId = frm.gClsPart.MakeID
      pRetMakeCode = frm.gClsPart.MakeCode
      pRetMakeName = frm.gClsPart.MakeName
      pRetPartId = frm.gClsPart.PartID
      pRetPartCode = frm.gClsPart.PartCode
      pRetPartName = frm.gClsPart.PartName
   End If
   Unload frm
   
   mLock.UnlockUI


BEFORE_EXIT:
   If Not pClsPart Is Nothing Then Set pClsPart = Nothing
   Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not pClsPart Is Nothing Then Set pClsPart = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpPartCode")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpPartCode", gErrhandler.LastErrMsg
End Sub


Private Sub cmdPart_Click()
On Error GoTo ErrHandle
Dim sRetMakeId As String
Dim sRetMakeCode As String
Dim sRetMakeName As String
Dim sRetPartId As String
Dim sRetPartCode As String
Dim sRetPartName As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpPartCode(sRetPartId, sRetPartCode, sRetPartName, sRetMakeId, sRetMakeCode, sRetMakeName)
   If Len(sRetPartCode) > 0 And Len(sRetPartName) > 0 Then
      txtPartMake.Text = sRetMakeCode
      mMakeID = sRetMakeId
      txtPartMakeName.Text = sRetMakeName
      txtPart.Text = sRetPartCode
      mPartID = sRetPartId
      txtPartName.Text = sRetPartName
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPart_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPartMake_Click()
On Error GoTo ErrHandle
Dim sRetMakeCode As String
Dim sRetMakeName As String
Dim sRetMakeId As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpMakeCode(sRetMakeCode, sRetMakeName, sRetMakeId)
   If Len(sRetMakeCode) > 0 And Len(sRetMakeName) > 0 Then
      txtPartMake.Text = sRetMakeCode
      mMakeID = sRetMakeId
      txtPartMakeName.Text = sRetMakeName
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPartMake_Click")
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
Dim errcode As Long

   If Not Validate_Data Then GoTo BEFORE_EXIT
   Call AddParameter
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP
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
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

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

Private Sub AddParameter()
On Error GoTo ErrHandle
Dim sDateTime As String
Dim sRepairDocNo As String
Dim sLikeYesNo As String
Dim sSPID As String
Dim sCompanyName As String

sDateTime = GetServerUserDate(True)

   'Select Case TreeReport.SelectedItem.Key
   Select Case fraReportCondition.tag

         
      Case "EMSR302"
         Set mClsReport = New clsRptEMSR302
         '===== Service Parameter ==========
         
         Call mClsReport.AddParam(gUser.ORG_ID, "ORG_ID")
         
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")

         Call mClsReport.AddParam(txtEqType(0).Text, "FROM_EQ_TYPE_CODE")
         Call mClsReport.AddParam(txtEqType(1).Text, "TO_EQ_TYPE_CODE")
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(MskMachine.Text, "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(mskDate(0).Text, "START_DOC_DATE")
            Call mClsReport.AddParam(mskDate(1).Text, "END_DOC_DATE")
         Else
            Call mClsReport.AddParam("", "START_DOC_DATE")
            Call mClsReport.AddParam("", "END_DOC_DATE")
         End If
         Call mClsReport.AddParam(txtDocNo.Text, "DOC_NO")
         If cboJobType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrFlagForJob(cboJobType.listindex), "FLAG_FOR_JOB")
         Else
            Call mClsReport.AddParam("", "FLAG_FOR_JOB")
         End If
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")
         Call mClsReport.AddParam(mskORG(1).Text, "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
      Case "EMSR303"
         Set mClsReport = New clsRptEMSR303
         '===== Service Parameter ==========
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")

         Call mClsReport.AddParam(txtEqType(0).Text, "FROM_EQ_TYPE_CODE")
         Call mClsReport.AddParam(txtEqType(1).Text, "TO_EQ_TYPE_CODE")
         
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(MskMachine.Text, "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         
         If cboServiceType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrFlagServiceType(cboServiceType.listindex), "SERVICE_TYPE")
         Else
            Call mClsReport.AddParam("", "SERVICE_TYPE")
         End If
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "START_DOC_DATE")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "END_DOC_DATE")
         Else
            Call mClsReport.AddParam("", "START_DOC_DATE")
            Call mClsReport.AddParam("", "END_DOC_DATE")
         End If
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")
         Call mClsReport.AddParam(mskORG(1).Text, "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
      Case "EMSR304"
         Set mClsReport = New clsRptEMSR304
         '===== Service Parameter ==========
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")

         Call mClsReport.AddParam(txtEqType(0).Text, "FROM_EQ_TYPE_CODE")
         Call mClsReport.AddParam(txtEqType(1).Text, "TO_EQ_TYPE_CODE")
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "START_DOC_DATE")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "END_DOC_DATE")
         Else
            Call mClsReport.AddParam("", "START_DOC_DATE")
            Call mClsReport.AddParam("", "END_DOC_DATE")
         End If
         Call mClsReport.AddParam(Trim$(MskMachine.tag), "DOH_ID")
         If cboServiceType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrFlagServiceType(cboServiceType.listindex), "SERVICE_TYPE")
            If mStrFlagServiceType(cboServiceType.listindex) = SEVICE_TYPE_CAR_FLAG Then
               If cboServiceCar.listindex <> -1 Then
                  Call mClsReport.AddParam(mStrServiceCarID(cboServiceCar.listindex), "SERVICE_CAR")
               Else
                  Call mClsReport.AddParam("", "SERVICE_CAR")
               End If
            Else
               Call mClsReport.AddParam("", "SERVICE_CAR")
            End If
         Else
            Call mClsReport.AddParam("", "SERVICE_TYPE")
            Call mClsReport.AddParam("", "SERVICE_CAR")
         End If
         
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")
         Call mClsReport.AddParam(mskORG(1).Text, "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(MskMachine.Text, "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         
      Case "EMSR307"
         Set mClsReport = New clsRptEMSR307
         '===== Service Parameter ==========
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")

         Call mClsReport.AddParam(txtEqType(0).Text, "FROM_EQ_TYPE_CODE")
         Call mClsReport.AddParam(txtEqType(1).Text, "TO_EQ_TYPE_CODE")
         Call mClsReport.AddParam(Trim$(mskORG(0).tag), "RENT_ORG_ID")
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(MskMachine.Text, "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         
         If optType1.value = True Then
            sSPID = CONST_SP_ID_VOL1
         ElseIf optType2.value = True Then
            sSPID = CONST_SP_ID_VOL2
         ElseIf optType3.value = True Then
            sSPID = CONST_SP_ID_VOL3
         End If
         Call mClsReport.AddParam(sSPID, "SP_ID")
         Call mClsReport.AddParam(Trim$(txtUnit.Text), "SRH_SCROPE")
         
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")
         Call mClsReport.AddParam(mskORG(1).Text, "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
      Case "EMSR308"
         Set mClsReport = New clsRptEMSR308
         '===== Service Parameter ==========
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If cboJobType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrFlagForJob(cboJobType.listindex), "FLAG_FOR_JOB")
         Else
            Call mClsReport.AddParam("", "FLAG_FOR_JOB")
         End If
         If chkFlagForTrans.value = CONST_CHECK_BOX_TRUE Then
            Call mClsReport.AddParam(FLAG_Y, "FLAG_FOR_TRANS")
         Else
            Call mClsReport.AddParam(FLAG_N, "FLAG_FOR_TRANS")
         End If
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(Trim$(MskMachine.Text), "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         Call mClsReport.AddParam(Trim$(MskMachine.tag), "DOH_ID")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "DATE_TO")
         Else
            Call mClsReport.AddParam("", "DATE_FROM")
            Call mClsReport.AddParam("", "DATE_TO")
         End If
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")

      Case "EMSR309"
         Set mClsReport = New clsRptEMSR309
         '===== Service Parameter ==========
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")
         
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(MskMachine.Text, "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         
         Call mClsReport.AddParam(txtEqType(0).Text, "FROM_EQ_TYPE_CODE")
         Call mClsReport.AddParam(txtEqType(1).Text, "TO_EQ_TYPE_CODE")
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "START_CLOSE_DATE")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "END_CLOSE_DATE")
         Else
            Call mClsReport.AddParam("", "START_CLOSE_DATE")
            Call mClsReport.AddParam("", "END_CLOSE_DATE")
         End If
         If cboServiceType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrFlagServiceType(cboServiceType.listindex), "SERVICE_TYPE")
            If mStrFlagServiceType(cboServiceType.listindex) = SEVICE_TYPE_CAR_FLAG Then
               If cboServiceCar.listindex <> -1 Then
                  Call mClsReport.AddParam(mStrServiceCarID(cboServiceCar.listindex), "DOH_ID_CAR")
               Else
                  Call mClsReport.AddParam("", "DOH_ID_CAR")
               End If
            Else
               Call mClsReport.AddParam("", "DOH_ID_CAR")
            End If
         Else
            Call mClsReport.AddParam("", "SERVICE_TYPE")
            Call mClsReport.AddParam("", "DOH_ID_CAR")
         End If
         
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")
         Call mClsReport.AddParam(mskORG(1).Text, "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         Call mClsReport.AddParam(cboServiceCar.Text, "DOH_NO_CAR")
         
      Case "EMSR310"
         Set mClsReport = New clsRptEMSR310
         '===== Service Parameter ==========
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")
         
         If chkAllOrg.value = 0 Then
            Call mClsReport.AddParam("N", "FLAG_ALL")
         Else
            Call mClsReport.AddParam("Y", "FLAG_ALL")
         End If
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "START_CLOSE_DATE")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "END_CLOSE_DATE")
         Else
            Call mClsReport.AddParam("", "START_CLOSE_DATE")
            Call mClsReport.AddParam("", "END_CLOSE_DATE")
         End If
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")
         Call mClsReport.AddParam(mskORG(1).Text, "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         
      Case "EMSR311"
         Set mClsReport = New clsRptEMSR311
         '===== Service Parameter ==========
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")

         Call mClsReport.AddParam(txtEqType(0).Text, "FROM_EQ_TYPE_CODE")
         Call mClsReport.AddParam(txtEqType(1).Text, "TO_EQ_TYPE_CODE")
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "START_CLOSE_DATE")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "END_CLOSE_DATE")
         Else
            Call mClsReport.AddParam("", "START_CLOSE_DATE")
            Call mClsReport.AddParam("", "END_CLOSE_DATE")
         End If
         '===== Report Parameter ==========
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")
         Call mClsReport.AddParam(mskORG(1).Text, "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         
      Case "EMSR312"
         Set mClsReport = New clsRptEMSR312
         '===== Service Parameter ==========
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")

         Call mClsReport.AddParam(txtEqType(0).Text, "FROM_EQ_TYPE_CODE")
         Call mClsReport.AddParam(txtEqType(1).Text, "TO_EQ_TYPE_CODE")
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "START_CLOSE_DATE")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "END_CLOSE_DATE")
         Else
            Call mClsReport.AddParam("", "START_CLOSE_DATE")
            Call mClsReport.AddParam("", "END_CLOSE_DATE")
         End If
         '===== Report Parameter ==========
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")
         Call mClsReport.AddParam(mskORG(1).Text, "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         
      Case "EMSR313"
         Set mClsReport = New clsRptEMSR313
         '===== Service Parameter ==========
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")
         Call mClsReport.AddParam("1", "SERVICE_OPTION")
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")
         Call mClsReport.AddParam(mskORG(1).Text, "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")

      Case "EMSR314"
         Set mClsReport = New clsRptEMSR314
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim$(MskMachine.tag), "DOH_ID")
         If cboMonth(0).listindex <> -1 Then
            Call mClsReport.AddParam(txtYear(0).Text & Format$(cboMonth(0).listindex + 1, "00"), "YEAR_MONTH")
         Else
            Call mClsReport.AddParam("", "YEAR_MONTH")
         End If
        '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         
      Case "EMSR316"
         Set mClsReport = New clsRptEMSR316
         '===== Service Parameter ==========
         Call mClsReport.AddParam(mskORG(0).tag, "FROM_ORG_ID")
         Call mClsReport.AddParam(mskORG(1).tag, "TO_ORG_ID")
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         If cboMonth(0).listindex <> -1 Then
            Call mClsReport.AddParam(Format$(cboMonth(0).listindex + 1, "00"), "BUDGET_MONTH")
            Call mClsReport.AddParam(txtYear(0).Text, "BUDGET_YEAR")
            Call mClsReport.AddParam(cboMonth(0).Text, "DIS_MONTH")
         Else
            Call mClsReport.AddParam("", "DIS_MONTH")
            Call mClsReport.AddParam("", "BUDGET_MONTH")
            Call mClsReport.AddParam("", "BUDGET_YEAR")
         End If
         
      Case "EMSR401"
         sRepairDocNo = ReplaceStarWithPercent(Trim$(txtDocNo.Text), sLikeYesNo)
         Set mClsReport = New clsRptEMSR401
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim(mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(Trim(mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "DATE_TO")
         Else
            Call mClsReport.AddParam("", "DATE_FROM")
            Call mClsReport.AddParam("", "DATE_TO")
         End If
         
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(Trim$(MskMachine.Text), "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         
         Call mClsReport.AddParam(sRepairDocNo, "DOC_NO")
         Call mClsReport.AddParam(sLikeYesNo, "DOC_NO_LIKE")
         
         If chkAllOrg.value = 0 Then
            Call mClsReport.AddParam("N", "FLAG_CLOSE_JOB_CANCEL")
         Else
            Call mClsReport.AddParam("Y", "FLAG_CLOSE_JOB_CANCEL")
         End If
         
         If cboFlagOwner.listindex <> -1 Then
            Call mClsReport.AddParam(mStrFlagOwner(cboFlagOwner.listindex), "FLAG_COLLECT_OWNER")
         Else
            Call mClsReport.AddParam("", "FLAG_COLLECT_OWNER")
         End If
         
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
      Case "EMSR403"
      Case "EMSR404"
         Set mClsReport = New clsRptEMSR404
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim(mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(Trim(mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "DATE_TO")
         Else
            Call mClsReport.AddParam("", "DATE_FROM")
            Call mClsReport.AddParam("", "DATE_TO")
         End If
         If cboJobType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrFlagForJob(cboJobType.listindex), "SERVICE_PRIVATE_TYPE")
         Else
            Call mClsReport.AddParam("", "SERVICE_PRIVATE_TYPE")
         End If
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(Trim$(MskMachine.Text), "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         sCompanyName = ReplaceStarWithPercent(Trim$(txtCompany.Text), sLikeYesNo)
         Call mClsReport.AddParam(Trim$(sCompanyName), "COMPANY_NAME")
         Call mClsReport.AddParam(Trim$(sLikeYesNo), "COMPANY_NAME_LIKE")
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         
      Case "EMSR406"
         Set mClsReport = New clsRptEMSR406
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim(mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(Trim(mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "DATE_TO")
         Else
            Call mClsReport.AddParam("", "DATE_FROM")
            Call mClsReport.AddParam("", "DATE_TO")
         End If
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")

      Case "EMSR407"
         Set mClsReport = New clsRptEMSR407
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim(mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(Trim(mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         
         If optType1.value = True Then
            sSPID = CONST_SP_ID_VOL1
         ElseIf optType2.value = True Then
            sSPID = CONST_SP_ID_VOL2
         ElseIf optType3.value = True Then
            sSPID = CONST_SP_ID_VOL3
         End If
         Call mClsReport.AddParam(sSPID, "SP_ID")
         Call mClsReport.AddParam(Trim$(txtUnit.Text), "SRH_SCROPE")
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")

      Case "EMSR409"
         Set mClsReport = New clsRptEMSR409
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim(mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(Trim(mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "DATE_TO")
         Else
            Call mClsReport.AddParam("", "DATE_FROM")
            Call mClsReport.AddParam("", "DATE_TO")
         End If
         If cboRepairType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrRepairType(cboRepairType.listindex).RepairTypeID, "REPAIR_TYPE_ID")
         Else
            Call mClsReport.AddParam("", "REPAIR_TYPE_ID")
         End If
         
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(MskMachine.Text, "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If

         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         If cboRepairType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrRepairType(cboRepairType.listindex).RepairTypeName, "REPAIR_TYPE_NAME")
         Else
            Call mClsReport.AddParam("", "REPAIR_TYPE_NAME")
         End If
         If cboRepairType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrRepairType(cboRepairType.listindex).RepairTypeCode, "REPAIR_TYPE_CODE")
         Else
            Call mClsReport.AddParam("", "REPAIR_TYPE_CODE")
         End If
      Case "EMSR410"
         Set mClsReport = New clsRptEMSR410
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim(mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(Trim(mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If cboMonth(0).listindex <> -1 Then
            Call mClsReport.AddParam(txtYear(0).Text & Format$(cboMonth(0).listindex + 1, "00"), "YEAR_MONTH_FROM")
         Else
            Call mClsReport.AddParam("", "YEAR_MONTH_FROM")
         End If
         If cboMonth(1).listindex > 0 Then
            Call mClsReport.AddParam(txtYear(1).Text & Format$(cboMonth(1).listindex, "00"), "YEAR_MONTH_TO")
         Else
            Call mClsReport.AddParam("", "YEAR_MONTH_TO")
         End If
                  
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(cboMonth(0).Text, "MONTH_NAME_FROM")
         Call mClsReport.AddParam(cboMonth(1).Text, "MONTH_NAME_TO")
         Call mClsReport.AddParam(txtYear(0).Text, "YEAR_FROM")
         Call mClsReport.AddParam(txtYear(1).Text, "YEAR_TO")
         
      Case "EMSR411"
         Set mClsReport = New clsRptEMSR411
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim(mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(Trim(mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         
         If cboRepairType.listindex <> -1 Then
            Call mClsReport.AddParam(mStrRepairType(cboRepairType.listindex).RepairTypeID, "REPAIR_TYPE_ID")
         Else
            Call mClsReport.AddParam("", "REPAIR_TYPE_ID")
         End If
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "DATE_TO")
         Else
            Call mClsReport.AddParam("", "DATE_FROM")
            Call mClsReport.AddParam("", "DATE_TO")
         End If
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE")
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
      Case "EMSR413"
         Set mClsReport = New clsRptEMSR413
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim(mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(Trim(mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(Trim$(MskMachine.Text), "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         If cboComponent.listindex <> -1 Then
            Call mClsReport.AddParam(mStrComponent(cboComponent.listindex), "FLAG_CHANGE_ENGINE_NO")
         Else
            Call mClsReport.AddParam("", "FLAG_CHANGE_ENGINE_NO")
         End If
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "DATE_TO")
         Else
            Call mClsReport.AddParam("", "DATE_FROM")
            Call mClsReport.AddParam("", "DATE_TO")
         End If
         Call mClsReport.AddParam(Trim$(MskMachine.tag), "DOH_ID")
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
      Case "EMSR414"
         Set mClsReport = New clsRptEMSR414
         '===== Service Parameter ==========
         Call mClsReport.AddParam(Trim(mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(Trim(mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "DATE_TO")
         Else
            Call mClsReport.AddParam("", "DATE_FROM")
            Call mClsReport.AddParam("", "DATE_TO")
         End If
         If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then
            Call mClsReport.AddParam(Trim$(MskMachine.Text), "DOH_NO")
         Else
            Call mClsReport.AddParam("", "DOH_NO")
         End If
         Call mClsReport.AddParam(Trim$(txtMeter(0).Text), "IN_METER_FROM")
         Call mClsReport.AddParam(Trim$(txtMeter(1).Text), "IN_METER_TO")
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE")
         Call mClsReport.AddParam(Trim$(txtEqMake.Text), "EQ_MAKE_CODE")
         Call mClsReport.AddParam(Trim$(""), "EQ_MODEL_CODE")
         Call mClsReport.AddParam(Trim$(txtPartMake.Text), "PART_MAKE_CODE")
         Call mClsReport.AddParam(Trim$(txtPart.Text), "PART_CODE")
         Call mClsReport.AddParam(Trim$(txtEqSystemCode.tag), "EQ_SYSTEM_ID")
                          
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(mskORG(0).Text, "ORG_CODE_SCODE")
         Call mClsReport.AddParam(txtOrgDesc(0).Text, "ORG_NAME")

         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME")
         Call mClsReport.AddParam(Trim$(txtEqMakeName.Text), "EQ_MAKE_NAME")
         Call mClsReport.AddParam(Trim$(txtPartMakeName.Text), "PART_MAKE_NAME")
         Call mClsReport.AddParam(Trim$(txtPartName.Text), "PART_NAME")
      Case "EMSR415"
         Set mClsReport = New clsRptEMSR415
         '===== Service Parameter ==========
         Call mClsReport.AddParam(SmartIIf(mskORG(0).Text = gConstOrgFormat, "", mskORG(0).Text), "ORG_FULLCODE_FROM")
         Call mClsReport.AddParam(SmartIIf(mskORG(1).Text = gConstOrgFormat, "", mskORG(1).Text), "ORG_FULLCODE_TO")
         Call mClsReport.AddParam(Trim(txtOrgDesc(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim(txtOrgDesc(1).Text), "ORG_NAME_TO")
         
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         If cboMonth(0).listindex <> -1 Then
            Call mClsReport.AddParam(txtYear(0).Text & Format$(cboMonth(0).listindex + 1, "00"), "YEAR_MONTH_FROM")
         Else
            Call mClsReport.AddParam("", "YEAR_MONTH_FROM")
         End If
         If cboMonth(1).listindex > 0 Then
            Call mClsReport.AddParam(txtYear(1).Text & Format$(cboMonth(1).listindex, "00"), "YEAR_MONTH_TO")
         Else
            Call mClsReport.AddParam("", "YEAR_MONTH_TO")
         End If
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(1).Text), "EQ_TYPE_NAME_TO")
         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(cboMonth(0).Text, "MONTH_NAME_FROM")
         Call mClsReport.AddParam(cboMonth(1).Text, "MONTH_NAME_TO")
         Call mClsReport.AddParam(txtYear(0).Text, "YEAR_FROM")
         Call mClsReport.AddParam(txtYear(1).Text, "YEAR_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc(0).Text), "EQ_TYPE_NAME")
         
      
      Case "EMSR417"
         Set mClsReport = New clsRptEMSR417
         '===== Service Parameter ==========
         
         Call mClsReport.AddParam(gUser.ORG_ID, "ORG_ID")
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call mClsReport.AddParam(Trim$(txtEqType(0).Text), "EQ_TYPE_CODE")

         Call mClsReport.AddParam(txtEqMake.Text, "EQ_MAKE_CODE")
         Call mClsReport.AddParam(txtEqModelCode.Text, "EQ_MODEL_CODE")

         Call mClsReport.AddParam(Trim(mskORG(0).tag), "OWNER_ORG_ID")
         Call mClsReport.AddParam(MskMachine.Text, "DOH_NO")
         
         If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "F104_DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(1).Text), "F104_DATE_TO")
         ElseIf mskDate(0).Text <> gConstMskDate Then
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "F104_DATE_FROM")
            Call mClsReport.AddParam(Trim$(mskDate(0).Text), "F104_DATE_TO")
         Else
            Call mClsReport.AddParam("", "F104_DATE_FROM")
            Call mClsReport.AddParam("", "F104_DATE_TO")
         End If


         Call mClsReport.AddParam(Trim$(txtEqMakeName.Text), "EQ_MAKE_NAME")
         Call mClsReport.AddParam(Trim$(txtEqModelName.Text), "EQ_MODEL_NAME")
         Call mClsReport.AddParam(Trim$(mskORG(0).Text & ":" & txtOrgDesc(0).Text), "OWNER_ORG_FULL")

         '===== Report Parameter ==========
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         
         
      Case "EMSR501"
      
         Set mClsReport = New clsRptEMSR501
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_501.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtEq_Type_501(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEq_Type_501(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_501(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_501(1).Text), "EQ_TYPE_NAME_TO")
         
      Case "EMSR502"
         Set mClsReport = New clsRptEMSR502
         
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_502.Text), "BUDGET_YEAR")
       
         Call mClsReport.AddParam(Trim$(mskOrg_502(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_502(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_502(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_502(1).Text), "ORG_NAME_TO")
         
      Case "EMSR503", "EMSR504"
         If fraReportCondition.tag = "EMSR503" Then
         Set mClsReport = New clsRptEMSR503
         ElseIf fraReportCondition.tag = "EMSR504" Then
         Set mClsReport = New clsRptEMSR504
         End If
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_503.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtEqType_503(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType_503(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc_503(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc_503(1).Text), "EQ_TYPE_NAME_TO")

         Call mClsReport.AddParam(Trim$(mskOrg_503(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_503(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_503(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_503(1).Text), "ORG_NAME_TO")
         
         Call mClsReport.AddParam(Trim$(cboType_503.listindex), "FLAG_ONWER_REPAIR")
         
         If OptType_503(0).value Then
               Call mClsReport.AddParam("TYPE_ORG", "TYPE")
          Else
               Call mClsReport.AddParam("TYPE_EQ_TYPE_CODE", "TYPE")
         End If

'         If OptRepair_503(0).Value Then
'               Call mClsReport.AddParam("REPAIR_OWN", "REPAIR")
'          Else
'               Call mClsReport.AddParam("REPAIR_OTHER", "REPAIR")
'         End If

         Case "EMSR505", "EMSR506"
         If fraReportCondition.tag = "EMSR505" Then
         Set mClsReport = New clsRptEMSR505
         ElseIf fraReportCondition.tag = "EMSR506" Then
         Set mClsReport = New clsRptEMSR506
         End If
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_505.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtEqType_505(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType_505(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc_505(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc_505(1).Text), "EQ_TYPE_NAME_TO")
         
         Call mClsReport.AddParam(Trim$(mskOrg_505(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_505(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_505(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_505(1).Text), "ORG_NAME_TO")
   
         If OptType(0).value Then
               Call mClsReport.AddParam("TYPE_ORG", "TYPE")
          Else
               Call mClsReport.AddParam("TYPE_EQ_TYPE_CODE", "TYPE")
         End If
         
         Case "EMSR507", "EMSR508"
         If fraReportCondition.tag = "EMSR507" Then
         Set mClsReport = New clsRptEMSR507
         ElseIf fraReportCondition.tag = "EMSR508" Then
         Set mClsReport = New ClsRptEMSR508
         End If
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_507.Text), "BUDGET_YEAR")
       
         Call mClsReport.AddParam(Trim$(mskOrg_507(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_507(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_507(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_507(1).Text), "ORG_NAME_TO")
         
         Case "EMSR509"
      
         Set mClsReport = New clsRptEMSR509
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_509.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtEq_Type_509(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEq_Type_509(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_509(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_509(1).Text), "EQ_TYPE_NAME_TO")
         
         Case "EMSR510"
         Set mClsReport = New clsRptEMSR510
         
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_510.Text), "BUDGET_YEAR")
       
         Call mClsReport.AddParam(Trim$(mskOrg_510(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_510(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_510(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_510(1).Text), "ORG_NAME_TO")
         
         Case "EMSR511"
         Set mClsReport = New clsRptEMSR511
   
         Call mClsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call mClsReport.AddParam(Trim$(MskMachine.tag), "DOH_ID")
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         
         Case "EMSR512"
         Set mClsReport = New clsRptEMSF501d
   
         Call mClsReport.AddParam("REPORT", "FORM")
         Call mClsReport.AddParam("A", "FLAG_ALL")
         Call mClsReport.AddParam(gUser.ORG_ID, "ORG_ID")
         Call mClsReport.AddParam(GetServerUserDate, "DATE_TIME")
         Call mClsReport.AddParam(txtBudgetYear.Text, "YEAR_REPORT")
         Call mClsReport.AddParam(txtEqType(0).Text, "F_EQ_TYPE_CODE")
         Call mClsReport.AddParam(txtEqType(1).Text, "T_EQ_TYPE_CODE")
         Call mClsReport.AddParam(SmartIIf(mskORG(0).Text = gConstOrgFormat, "", Format_Org(mskORG(0).Text, False)), "F_ORG_CODE")
         Call mClsReport.AddParam(SmartIIf(mskORG(1).Text = gConstOrgFormat, "", Format_Org(mskORG(1).Text, False)), "T_ORG_CODE")
         Call mClsReport.AddParam(mStrPlanRepairEq(cboPlanRepairEqStatus.listindex), "STATUS")
         
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddParameter")
   err.Raise gErrhandler.LastErrNo, "AddParameter", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Condition_P601(ByVal sDocNo As String, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long

   
   Validate_Condition_P601 = False
   
   If Len(sDocNo) = 0 Then
      If isRequire Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Validate_Condition_P601 = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E4_GetRepairReq", pSASD, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'   If Not modutil.CallService(gSaSc, "E4_GetRepairReq", pSASD, lngSout) Then
'      GoTo BEFORE_EXIT
'   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , pCaption) Then
      GoTo BEFORE_EXIT
   End If
   
   Validate_Condition_P601 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_P601")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_P601", gErrhandler.LastErrMsg
End Function

Private Function Validate_Condition_P104(ByVal sDocNo As String, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pSASD As Long
   
   Validate_Condition_P104 = False
   
   
   If Len(sDocNo) = 0 Then
      If isRequire Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Validate_Condition_P104 = True
      End If
      GoTo BEFORE_EXIT
   End If


   strServiceName = "E3_GetPartReq"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "DOC_NO", sDocNo) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'   If Not modutil.CallService(gSaSc, strServiceName, lngSin, lngSout) Then
'      GoTo BEFORE_EXIT
'   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , pCaption) Then
      GoTo BEFORE_EXIT
   End If

   Validate_Condition_P104 = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_P104")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_P104", gErrhandler.LastErrMsg
End Function
   


Private Function Validate_Condition_Date_FromTo(ByVal isRequire As Boolean) As Boolean
On Error GoTo ErrHandle


   Validate_Condition_Date_FromTo = False

   If isRequire Then
      If Not Validate_Date_MaskEd(mskDate(0), lblMskDate(0).Caption, True) Then
         Me.Enabled = True
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date(mskDate(0).Text, isRequire, , lblMskDate(0).Caption, , False) Then
         Me.Enabled = True
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If mskDate(1).Text <> gConstMskDate Then
         If Not Validate_Date(mskDate(1), isRequire, , "ถึงวันที่", , False) Then
            Me.Enabled = True
            If mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "จากวันที่", "ถึงวันที่") Then
            Me.Enabled = True
            If mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Else
         mskDate(1).Text = mskDate(0).Text
      End If
   Else
      If mskDate(1).Text <> gConstMskDate Then
         MsgBox GetMsg(Missing_Data, lblMskDate(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskDate(0).Enabled Then mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_Condition_Date_FromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_Date_FromTo")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_Date_FromTo", gErrhandler.LastErrMsg
End Function

Private Function Validate_Condition_YearMonth_FromTo(ByVal isRequire As Boolean) As Boolean
On Error GoTo ErrHandle
Dim blInputMonthFrom As Boolean
Dim blInputMonthTo As Boolean
Dim blInputYearFrom As Boolean
Dim blInputYearTo As Boolean

   Validate_Condition_YearMonth_FromTo = False
   
   If cboMonth(0).listindex <> -1 Then blInputMonthFrom = True
   If (cboMonth(1).listindex <> -1 And cboMonth(1).listindex <> 0) Then blInputMonthTo = True
   If Len(txtYear(0).Text) > 0 Then blInputYearFrom = True
   If Len(txtYear(1).Text) > 0 Then blInputYearTo = True
   
   
   If isRequire Then
      If Not blInputMonthFrom And Not blInputMonthTo Then
         MsgBox GetMsg(Missing_Data, lblMonth(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboMonth(0).Enabled Then cboMonth(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If blInputMonthFrom Then
      If blInputYearFrom Then
         If blInputMonthTo Then
            If blInputYearTo Then
               'input From(Month,Year) To(Month,Year)
               If Not Validate_Year(txtYear(0), True, "พ.ศ. จาก") Then
                  Me.Enabled = True
                  If txtYear(0).Enabled Then txtYear(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
               If Not Validate_Year(txtYear(1), True, "พ.ศ. ถึง") Then
                  Me.Enabled = True
                  If txtYear(1).Enabled Then txtYear(1).SetFocus
                  GoTo BEFORE_EXIT
               End If
               'Check From > To ?
               If val(txtYear(0).Text) > val(txtYear(1).Text) Then
                  MsgBox GetMsg(No_Data_Match, "พ.ศ.", "พ.ศ.จากมากกว่าถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
                  Me.Enabled = True
                  If txtYear(0).Enabled Then txtYear(0).SetFocus
                  GoTo BEFORE_EXIT
               Else
                  If val(txtYear(0).Text & Format$(cboMonth(0).listindex + 1, "00")) > val(txtYear(1).Text & Format$((cboMonth(1).listindex), "00")) Then
                    MsgBox GetMsg(No_Data_Match, "เดือน", "เดือนจากมากกว่าถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
                    Me.Enabled = True
                    If cboMonth(0).Enabled Then cboMonth(0).SetFocus
                    GoTo BEFORE_EXIT
                  End If
               End If
            Else
               'input From(Month,Year) To(Month)
               MsgBox GetMsg(Missing_Data, "พ.ศ. ถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtYear(1).Enabled Then txtYear(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         Else
            If blInputYearTo Then
               'input From(Month,Year) To(Year)
               MsgBox GetMsg(Missing_Data, "เดือน ถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If cboMonth(1).Enabled Then cboMonth(1).SetFocus
               GoTo BEFORE_EXIT
            Else
               'input From(Month,Year) To()
               If Not Validate_Year(txtYear(0), True, "พ.ศ. จาก") Then
                  Me.Enabled = True
                  If txtYear(0).Enabled Then txtYear(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
               'Set To = From
               cboMonth(1).listindex = cboMonth(0).listindex + 1 '+FreeSpace
               txtYear(1).Text = txtYear(0).Text
            End If
         End If
      Else
         'input From(Month,)
         MsgBox GetMsg(Missing_Data, "พ.ศ. จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtYear(0).Enabled Then txtYear(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      If blInputYearFrom Then
         'input From(,Year)
         MsgBox GetMsg(Missing_Data, "เดือน จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboMonth(0).Enabled Then cboMonth(0).SetFocus
         GoTo BEFORE_EXIT
      Else
         If blInputMonthTo Or blInputYearTo Then
            'input From(,) To([Month],[Year])
            MsgBox GetMsg(Missing_Data, "เดือน จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboMonth(0).Enabled Then cboMonth(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   Validate_Condition_YearMonth_FromTo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_YearMonth_FromTo")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_YearMonth_FromTo", gErrhandler.LastErrMsg
End Function


      
Private Function Validate_Condition_Org_FromTo(ByVal isRequire As Boolean) As Boolean
On Error GoTo ErrHandle

Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String

Dim blInputOrgFrom As Boolean
Dim blInputOrgTo As Boolean

Dim sOrgFrom As String
Dim sOrgTo As String

   Validate_Condition_Org_FromTo = False


    If mskORG(0).Text <> gConstOrgAddressFormat Then blInputOrgFrom = True
    If mskORG(1).Text <> gConstOrgAddressFormat Then blInputOrgTo = True

   If isRequire Then
      If Not blInputOrgFrom Then
         MsgBox GetMsg(Missing_Data, lblOrg(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskORG(0).Enabled Then mskORG(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If blInputOrgFrom Then
      If blInputOrgTo Then
         'input From and To
         If Not Validate_Condition_Org(pCode, pSubCode, mskORG(0).Text, sRetOrgID, sRetOrgName, True, lblOrg(0).Caption) Then
            Me.Enabled = True
            If mskORG(0).Enabled Then mskORG(0).SetFocus
            GoTo BEFORE_EXIT
         Else
            mskORG(0).Text = pCode & "-" & pSubCode
            mskORG(0).tag = sRetOrgID
            txtOrgDesc(0).Text = sRetOrgName
         End If
         
         If Not Validate_Condition_Org(pCode, pSubCode, mskORG(1).Text, sRetOrgID, sRetOrgName, False, lblOrg(0).Caption) Then
            Me.Enabled = True
            If mskORG(1).Enabled Then mskORG(1).SetFocus
            GoTo BEFORE_EXIT
         Else
            If Format_Org(pCode & pSubCode, True) <> gConstOrgFormat Then
               mskORG(1) = Format_Org(pCode & pSubCode, True)
            Else
               mskORG(1).Text = mskORG(0).Text
            End If
            mskORG(1).tag = sRetOrgID
            txtOrgDesc(1).Text = sRetOrgName
         End If
'         'Check From > To ?
'         sOrgFrom = Replace(mskOrg(0).Text, "-", "")
'         sOrgFrom = Replace(sOrgFrom, "_", "0")
'
'         sOrgTo = Replace(mskOrg(1).Text, "-", "")
'         sOrgTo = Replace(sOrgTo, "_", "0")

         
         If mskORG(0).Text > mskORG(1).Text Then
            MsgBox GetMsg(No_Data_Match, "หน่วยงาน", "รหัสหน่วยงานจากมากกว่าถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If mskORG(0).Enabled Then mskORG(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Else
         'input From only
         If Not Validate_Condition_Org(pCode, pSubCode, mskORG(0).Text, sRetOrgID, sRetOrgName, True, lblOrg(0).Caption) Then
            Me.Enabled = True
            If mskORG(0).Enabled Then mskORG(0).SetFocus
            GoTo BEFORE_EXIT
         Else
            mskORG(0).Text = pCode & "-" & pSubCode
            mskORG(0).tag = sRetOrgID
            txtOrgDesc(0).Text = sRetOrgName
            'Set To = From
            mskORG(1).Text = pCode & "-" & pSubCode
            mskORG(1).tag = sRetOrgID
            txtOrgDesc(1).Text = sRetOrgName
         End If
         
      End If
   Else
      If blInputOrgTo Then
         'input  To only
         MsgBox GetMsg(Missing_Data, lblOrg(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskORG(0).Enabled Then mskORG(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If


   Validate_Condition_Org_FromTo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_Org_FromTo")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_Org_FromTo", gErrhandler.LastErrMsg
End Function



      
      
Private Function Validate_Condition_Org(pCode As String, pSCode As String, ByVal pOrgCodeSCode As String, pRetOrgID As String, pRetOrgName As String, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim strServiceName As String
Dim code As String
Dim codeSub As String

   Validate_Condition_Org = False
   
   
   If pOrgCodeSCode = gConstOrgAddressFormat Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         pCode = Left$(gConstOrgAddressFormat, 3)
         pSCode = Right$(gConstOrgAddressFormat, 2)
         Validate_Condition_Org = True
      End If
      GoTo BEFORE_EXIT
   End If
         
   
   pCode = Left$(pOrgCodeSCode, 3)
   pSCode = Right$(pOrgCodeSCode, 2)
   'Pad zero
   pCode = Trim$(Replace$(pCode, "_", "0"))
   If Len(Trim$(Replace$(pSCode, "_", ""))) = 0 Then
      pSCode = "00"
   End If

   
   strServiceName = "E1_GetOrg"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_INT_TYPE", gOrgIntType.Internal) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_CODE", pCode) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_SUBCODE", pSCode) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'   If Not modutil.CallService(gSaSc, strServiceName, lngSin, lngSout) Then
'      GoTo BEFORE_EXIT
'   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, pCaption) Then
      GoTo BEFORE_EXIT
   End If

   pRetOrgID = gSASc.SASDGetValue(lngSout, "ORG_ID")
   pRetOrgName = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   
   Validate_Condition_Org = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_Org")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
      
      
Private Function Validate_Condition_Combo(ByVal cbo As ComboBox, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle

   Validate_Condition_Combo = False
   
   If cbo.listindex = -1 Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         Validate_Condition_Combo = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   Validate_Condition_Combo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_Combo")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_Combo", gErrhandler.LastErrMsg
End Function
   

Private Function Validate_Condition_Machine(ByVal sDohNo As String, ByVal isRequire As Boolean, ByVal pCaption As String, retDohID As String) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   

   Validate_Condition_Machine = False
   
   If sDohNo = gConstMachineFormat8 Or sDohNo = gConstMachineFormat9 Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         Validate_Condition_Machine = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   If Not Validate_MskMachine(MskMachine, isRequire, pCaption) Then GoTo BEFORE_EXIT
   
   
   strServiceName = "E1_GetEquip"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(sDohNo, False)) Then GoTo BEFORE_EXIT
'   If Not modutil.CallService(gSaSc, strServiceName, lngSin, lngSout) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, lngSout) Then GoTo BEFORE_EXIT
   
   retDohID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   
   
   Validate_Condition_Machine = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_Combo")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_Combo", gErrhandler.LastErrMsg
End Function
      



Private Function Validate_Condition_Text(ByVal sText As String, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
   Validate_Condition_Text = False
   
   If Len(sText) = 0 Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         Validate_Condition_Text = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   
   Validate_Condition_Text = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_Text")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_Text", gErrhandler.LastErrMsg
End Function
   



Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sYear As String, sOrg_From As String
Dim sOrg_To As String

Validate_Data = False

   'Select Case TreeReport.SelectedItem.Key
   Select Case fraReportCondition.tag
      
         
      Case "EMSR302"
         If Not Validate_EMSR302 Then GoTo BEFORE_EXIT
      Case "EMSR303"
         If Not Validate_EMSR303 Then GoTo BEFORE_EXIT
      Case "EMSR304"
         If Not Validate_EMSR304 Then GoTo BEFORE_EXIT
      Case "EMSR307"
         If Not Validate_EMSR307 Then GoTo BEFORE_EXIT
      Case "EMSR308"
         If Not Validate_EMSR308 Then GoTo BEFORE_EXIT
      Case "EMSR309"
         If Not Validate_EMSR309 Then GoTo BEFORE_EXIT
      Case "EMSR310"
         If Not Validate_EMSR310 Then GoTo BEFORE_EXIT
      Case "EMSR311"
         If Not Validate_EMSR311 Then GoTo BEFORE_EXIT
      Case "EMSR312"
         If Not Validate_EMSR312 Then GoTo BEFORE_EXIT
      Case "EMSR313"
         If Not Validate_EMSR313 Then GoTo BEFORE_EXIT
      Case "EMSR314"
         If Not Validate_EMSR314 Then GoTo BEFORE_EXIT
      Case "EMSR316"
         If Not Validate_EMSR316 Then GoTo BEFORE_EXIT
            
      Case "EMSR401"
         If Not Validate_EMSR401 Then GoTo BEFORE_EXIT
      Case "EMSR403"
      Case "EMSR404"
         If Not Validate_EMSR404 Then GoTo BEFORE_EXIT
      Case "EMSR406"
         If Not Validate_EMSR406 Then GoTo BEFORE_EXIT
      Case "EMSR407"
         If Not Validate_EMSR407 Then GoTo BEFORE_EXIT
      Case "EMSR409"
         If Not Validate_EMSR409 Then GoTo BEFORE_EXIT
      Case "EMSR410"
         If Not Validate_EMSR410 Then GoTo BEFORE_EXIT
      Case "EMSR411"
         If Not Validate_EMSR411 Then GoTo BEFORE_EXIT
      Case "EMSR413"
         If Not Validate_EMSR413 Then GoTo BEFORE_EXIT
      Case "EMSR414"
         If Not Validate_EMSR414 Then GoTo BEFORE_EXIT
      Case "EMSR415"
         If Not Validate_EMSR415 Then GoTo BEFORE_EXIT
      Case "EMSR417"
         If Not Validate_EMSR416 Then GoTo BEFORE_EXIT
         
         
      Case "EMSR501"
         If Not Validate_EMS501 Then GoTo BEFORE_EXIT
      Case "EMSR502"
         If Not Validate_EMS502 Then GoTo BEFORE_EXIT
      Case "EMSR503", "EMSR504"
         If Not Validate_EMS503_504 Then GoTo BEFORE_EXIT
      Case "EMSR505", "EMSR506"
         If Not Validate_EMS505_506 Then GoTo BEFORE_EXIT
         If Trim$(mskOrg_505(0).Text) <> gConstOrgAddressFormat And _
            Trim$(mskOrg_505(1).Text) <> gConstOrgAddressFormat Then
            sOrg_From = Format_OrgAddress(mskOrg_505(0).Text, False)
            sOrg_To = Format_OrgAddress(mskOrg_505(1).Text, False)
         Else
            sOrg_From = ""
            sOrg_To = ""
         End If
         sYear = Trim$(txtYear_505.Text)
         If Not ConfirmUpdate_ToDB(sYear, sOrg_From, sOrg_To) Then GoTo BEFORE_EXIT
         
      Case "EMSR507", "EMSR508"
         If Not Validate_EMS507_508 Then GoTo BEFORE_EXIT
         If Trim$(mskOrg_507(0).Text) <> gConstOrgAddressFormat And _
            Trim$(mskOrg_507(1).Text) <> gConstOrgAddressFormat Then
            sOrg_From = Format_OrgAddress(mskOrg_507(0).Text, False)
            sOrg_To = Format_OrgAddress(mskOrg_507(1).Text, False)
         Else
            sOrg_From = ""
            sOrg_To = ""
         End If
         sYear = Trim$(txtYear_507.Text)
         If Not ConfirmUpdate_ToDB(sYear, sOrg_From, sOrg_To) Then GoTo BEFORE_EXIT
      Case "EMSR509"
         If Not Validate_EMS509 Then GoTo BEFORE_EXIT
         sYear = Trim$(txtYear_509.Text)
         sOrg_From = "": sOrg_To = ""
         If Not ConfirmUpdate_ToDB(sYear, sOrg_From, sOrg_To) Then GoTo BEFORE_EXIT
      Case "EMSR510"
         If Not Validate_EMS510 Then GoTo BEFORE_EXIT
         If Trim$(mskOrg_510(0).Text) <> gConstOrgAddressFormat And _
            Trim$(mskOrg_510(1).Text) <> gConstOrgAddressFormat Then
            sOrg_From = Format_OrgAddress(mskOrg_510(0).Text, False)
            sOrg_To = Format_OrgAddress(mskOrg_510(1).Text, False)
         Else
            sOrg_From = ""
            sOrg_To = ""
         End If
         sYear = Trim$(txtYear_510.Text)
         If Not ConfirmUpdate_ToDB(sYear, sOrg_From, sOrg_To) Then GoTo BEFORE_EXIT
      Case "EMSR511"
         If Not Validate_EMSR511 Then GoTo BEFORE_EXIT
      Case "EMSR512"
         If Not Validate_EMSR512 Then GoTo BEFORE_EXIT
   End Select

If chkToFile.value Then
   If Trim$(txtToFile.Text) = "" Then
     Call MsgBox("กรุณาเลือกหรือสร้างชื่อ File ที่จะบันทึก", vbExclamation, MSG_TITLE_EXCLAMATION)
     If cmdToFile.Enabled Then cmdToFile.SetFocus
     GoTo BEFORE_EXIT
   End If
   
   If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
   
End If

Validate_Data = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Function ConfirmUpdate_ToDB(ByVal sYear As String, ByVal sOrg_From As String, ByVal sOrg_To As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long, lngCount As Long
Dim sData As String, sMsg As String
Dim sThaiDetail As String
Dim mServiceName As String

ConfirmUpdate_ToDB = False
sMsg = "ไม่สามารถประมวลผลซ่อมปรับปรุงสภาพได้"


pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Trim$(sOrg_From) <> "" And Trim$(sOrg_To) <> "" Then
   If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_FROM", sOrg_From) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_TO", sOrg_To) Then GoTo BEFORE_EXIT
End If

mServiceName = "E5_UpdActualPlan"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, sMsg, mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) >= RET_DATA_NOT_FOUND Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sMsg = sMsg & "เนื่องจาก" & vbNewLine & "ไม่พบข้อมูลเครื่องจักรกล"
   ConfirmUpdate_ToDB = True
   'Call GetResMsg(0, sMsg, sData, vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
   
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sThaiDetail = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

ConfirmUpdate_ToDB = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmUpdate_ToDB")
   err.Raise gErrhandler.LastErrNo, "ConfirmUpdate_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR302() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String

Dim sRetDohID As String
Dim blInputDateFrom As Boolean
Dim blInputDateTo As Boolean
Dim blInputMachine As Boolean
Dim blInputDocNo As Boolean

Validate_EMSR302 = False

   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(0).Text <> gConstMskDate Then blInputDateFrom = True
   If mskDate(1).Text <> gConstMskDate Then blInputDateTo = True
   
   If (MskMachine.Text <> gConstMachineFormat8) Then
      If (MskMachine.Text <> gConstMachineFormat9) Then
         blInputMachine = True
      End If
   End If
   If txtDocNo.Text <> "" Then blInputDocNo = True
   
   If blInputDateFrom = False Then
      If blInputDateTo = False Then
         If blInputMachine = False Then
            If blInputDocNo = False Then  'Need minimum 1 condition
               Call GetResMsg(0, GetMsg(Missing_Data, lblMskDate(0).Caption & " หรือ " & lblMskMachine.Caption & " หรือ " & lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If


   If Not Validate_Condition_Date_FromTo(False) Then GoTo BEFORE_EXIT

   
   If Not Validate_Condition_Machine(MskMachine.Text, False, lblMskMachine.Caption, sRetDohID) Then
      Me.Enabled = True
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskMachine.tag = sRetDohID
   End If
   
   If Not Validate_Condition_Text(txtDocNo.Text, False, lblDocNo.Caption) Then
      Me.Enabled = True
      If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_Combo(cboJobType, True, lblJobType.Caption) Then
      Me.Enabled = True
      If cboJobType.Enabled Then cboJobType.SetFocus
      GoTo BEFORE_EXIT
   End If
        
Validate_EMSR302 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR302")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR302", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR303() As Boolean
On Error GoTo ErrHandle
Validate_EMSR303 = False
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetEqTypeName As String
   
'   If Not Global_Validate_OrgCode_FromTo(mskOrg(0), mskOrg(1), txtOrgDesc(0), txtOrgDesc(1)) Then GoTo BEFORE_EXIT
'   If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1)) Then GoTo BEFORE_EXIT
       
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
       
   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   
Validate_EMSR303 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR303")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR303", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR304() As Boolean
On Error GoTo ErrHandle

   Validate_EMSR304 = False
   
Dim sRetEqTypeName As String
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetDohID As String

Dim blInputDateFrom As Boolean
Dim blInputDateTo As Boolean
Dim blInputMachine As Boolean

'   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1)) Then GoTo BEFORE_EXIT
'   If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1)) Then GoTo BEFORE_EXIT
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
           
   If mskDate(0).Text <> gConstMskDate Then blInputDateFrom = True
   If mskDate(1).Text <> gConstMskDate Then blInputDateTo = True
   If (MskMachine.Text <> gConstMachineFormat8) Then
      If (MskMachine.Text <> gConstMachineFormat9) Then
         blInputMachine = True
      End If
   End If
   
   If blInputDateFrom = False Then
      If blInputDateTo = False Then
         If blInputMachine = False Then
           'Need minimum 1 condition
            Call GetResMsg(0, GetMsg(Missing_Data, lblMskDate(0).Caption & " หรือ " & lblMskMachine.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   
   If Not Validate_Condition_Date_FromTo(False) Then GoTo BEFORE_EXIT
   
   If MskMachine.Text <> gConstMachineFormat9 Then
      If Not Validate_Condition_Machine(MskMachine.Text, False, lblMskMachine.Caption, sRetDohID) Then
         Me.Enabled = True
         If MskMachine.Enabled Then MskMachine.SetFocus
         GoTo BEFORE_EXIT
      Else
         MskMachine.tag = sRetDohID
      End If
   End If
   
   If Not Validate_Condition_Combo(cboServiceType, True, lblServiceType.Caption) Then
      Me.Enabled = True
      If cboServiceType.Enabled Then cboServiceType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboServiceType.listindex <> -1 Then
      If mStrFlagServiceType(cboServiceType.listindex) = SEVICE_TYPE_CAR_FLAG Then
         If Not Validate_Condition_Combo(cboServiceCar, True, lblServiceCar.Caption) Then
            Me.Enabled = True
            If cboServiceCar.Enabled Then cboServiceCar.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

      
   Validate_EMSR304 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR304")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR304", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR307() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetEqTypeName As String

Validate_EMSR307 = False
   
'   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1)) Then GoTo BEFORE_EXIT
'   If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1)) Then GoTo BEFORE_EXIT
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Condition_Text(txtUnit.Text, True, lblDeadline.Caption) Then
      Me.Enabled = True
      If txtUnit.Enabled Then txtUnit.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(Format(txtUnit.Text, "###0")) > 50 Then
      MsgBox GetMsg(Invalid_Data, lblDeadline.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtUnit.Enabled Then txtUnit.SetFocus
      GoTo BEFORE_EXIT
   End If


Validate_EMSR307 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR307")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR307", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR308() As Boolean
On Error GoTo ErrHandle
Dim sRetDohID As String

Validate_EMSR308 = False


   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   
   If Not Validate_Condition_Machine(MskMachine.Text, True, lblMskMachine.Caption, sRetDohID) Then
      Me.Enabled = True
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskMachine.tag = sRetDohID
   End If
   
   If Not Validate_Condition_Combo(cboJobType, True, lblJobType.Caption) Then
      Me.Enabled = True
      If cboJobType.Enabled Then cboJobType.SetFocus
      GoTo BEFORE_EXIT
   End If

Validate_EMSR308 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR308")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR308", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR309() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetEqTypeName As String

Validate_EMSR309 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   
   If Not Validate_Condition_Combo(cboServiceType, False, lblServiceType.Caption) Then
      Me.Enabled = True
      If cboServiceType.Enabled Then cboServiceType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboServiceType.listindex <> -1 Then
      If mStrFlagServiceType(cboServiceType.listindex) = SEVICE_TYPE_CAR_FLAG Then
         If Not Validate_Condition_Combo(cboServiceCar, True, lblServiceCar.Caption) Then
            Me.Enabled = True
            If cboServiceCar.Enabled Then cboServiceCar.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

Validate_EMSR309 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR309")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR309", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR310() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String

Validate_EMSR310 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   
   Validate_EMSR310 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR310")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR310", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR311() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetEqTypeName As String
Validate_EMSR311 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   

Validate_EMSR311 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR311")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR311", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR312() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetEqTypeName As String

Validate_EMSR312 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   
Validate_EMSR312 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR312")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR312", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR313() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String

Validate_EMSR313 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
Validate_EMSR313 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR313")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR313", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR314() As Boolean
On Error GoTo ErrHandle
Dim sRetDohID As String

   Validate_EMSR314 = False
   
   If Not Validate_Condition_Machine(MskMachine.Text, True, lblMskMachine.Caption, sRetDohID) Then
      Me.Enabled = True
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskMachine.tag = sRetDohID
   End If
   
   If Not Validate_Condition_Combo(cboMonth(0), True, lblMonth(0).Caption) Then
      Me.Enabled = True
      If cboMonth(0).Enabled Then cboMonth(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Year(txtYear(0), True, lblYear(0).Caption) Then
      Me.Enabled = True
      If txtYear(0).Enabled Then txtYear(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_EMSR314 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR314")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR314", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR316() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Validate_EMSR316 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_Combo(cboMonth(0), True, lblMonth(0).Caption) Then
      Me.Enabled = True
      If cboMonth(0).Enabled Then cboMonth(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Year(txtYear(0), True, lblYear(0).Caption) Then
      Me.Enabled = True
      If txtYear(0).Enabled Then txtYear(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_EMSR316 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR316")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR316", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR401() As Boolean
On Error GoTo ErrHandle
 
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String

Dim blInputDateFrom As Boolean
Dim blInputDateTo As Boolean
Dim blInputEqType As Boolean
Dim blInputDocNo As Boolean
Dim blInputMachine As Boolean
Dim sRetEqTypeName As String

Validate_EMSR401 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate Then blInputDateFrom = True
   If mskDate(1).Text <> gConstMskDate Then blInputDateTo = True
   If txtEqType(0).Text <> "" Then blInputEqType = True
   If txtDocNo.Text <> "" Then blInputDocNo = True
   If MskMachine.Text <> gConstMachineFormat8 And MskMachine.Text <> gConstMachineFormat9 Then blInputMachine = True
   
   If blInputDateFrom = False Then
      If blInputDateTo = False Then
         If blInputEqType = False Then
            If blInputDocNo = False Then  'Need minimum 1 condition
               If blInputMachine = False Then
                  Call GetResMsg(0, GetMsg(Missing_Data, lblMskDate(0).Caption & " หรือ " & lblEqType(0).Caption & " หรือ " & lblDocNo.Caption & " หรือ " & lblMskMachine.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
      End If
   End If

   If Not Validate_Condition_Date_FromTo(False) Then GoTo BEFORE_EXIT
   
   If Not Validate_Condition_Text(txtDocNo.Text, False, lblDocNo.Caption) Then
      Me.Enabled = True
      If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Machine(MskMachine.Text, False, "หมายเลขเครื่องจักรกล") Then
      Me.Enabled = True
      If MskMachine.Enabled Then
         MskMachine.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_Combo(cboFlagOwner, False, lblFlagOwner.Caption) Then
      Me.Enabled = True
      If cboFlagOwner.Enabled Then cboFlagOwner.SetFocus
      GoTo BEFORE_EXIT
   End If
   
Validate_EMSR401 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR401")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR401", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR404() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetDohID As String
Validate_EMSR404 = False
Dim sRetEqTypeName As String
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Condition_Machine(MskMachine.Text, False, lblMskMachine.Caption, sRetDohID) Then
      Me.Enabled = True
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskMachine.tag = sRetDohID
   End If
   
   If Not Validate_Condition_Combo(cboJobType, False, lblJobType.Caption) Then
      Me.Enabled = True
      If cboJobType.Enabled Then cboJobType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_Text(txtCompany.Text, False, lblCompany.Caption) Then
      Me.Enabled = True
      If txtCompany.Enabled Then txtCompany.SetFocus
      GoTo BEFORE_EXIT
   End If
    
Validate_EMSR404 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR404")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR404", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR406() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetProgressCode As String
Dim sRetProgressName As String

Validate_EMSR406 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   
   Validate_EMSR406 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR406")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR406", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR407() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetEqTypeName As String

Validate_EMSR407 = False

   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Condition_Text(txtUnit.Text, True, lblDeadline.Caption) Then
      Me.Enabled = True
      If txtUnit.Enabled Then txtUnit.SetFocus
      GoTo BEFORE_EXIT
   End If

Validate_EMSR407 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR407")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR407", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR409() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetEqTypeName As String
Dim sRetDohID As String
Validate_EMSR409 = False
      
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Condition_Machine(MskMachine.Text, False, lblMskMachine.Caption, sRetDohID) Then
      Me.Enabled = True
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskMachine.tag = sRetDohID
   End If

   Validate_EMSR409 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR409")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR409", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR410() As Boolean
On Error GoTo ErrHandle

   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_YearMonth_FromTo(True) Then GoTo BEFORE_EXIT
   
   Validate_EMSR410 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR410")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR410", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR411() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetEqTypeName As String

Validate_EMSR411 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Condition_Date_FromTo(True) Then GoTo BEFORE_EXIT
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
Validate_EMSR411 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR411")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR411", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR413() As Boolean
On Error GoTo ErrHandle
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
Dim sRetDohID As String
Dim sRetEqTypeName As String

Dim blInputDateFrom As Boolean
Dim blInputDateTo As Boolean
Dim blInputMachine As Boolean

Validate_EMSR413 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), , blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate Then blInputDateFrom = True
   If mskDate(1).Text <> gConstMskDate Then blInputDateTo = True
   If (MskMachine.Text <> gConstMachineFormat8) Then
      If (MskMachine.Text <> gConstMachineFormat9) Then
         blInputMachine = True
      End If
   End If
   
   If blInputDateFrom = False Then
      If blInputDateTo = False Then
         If blInputMachine = False Then
           'Need minimum 1 condition
            Call GetResMsg(0, GetMsg(Missing_Data, lblMskDate(0).Caption & " หรือ " & lblMskMachine.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
     
   If Not Validate_Condition_Date_FromTo(False) Then GoTo BEFORE_EXIT
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Condition_Machine(MskMachine.Text, False, lblMskMachine.Caption, sRetDohID) Then
      Me.Enabled = True
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskMachine.tag = sRetDohID
   End If
      
   
   Validate_EMSR413 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR413")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR413", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR414() As Boolean
On Error GoTo ErrHandle

Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String

Dim sRetEqTypeName As String
Dim sRetEQMakeName As String
Dim sRetPartMakeCode As String
Dim sRetPartMakeName As String
Dim sRetPartName As String
Dim sRetDohID As String
Dim sEqSystemID As String
Dim sEqSystemName As String

Dim blInputDateFrom As Boolean
Dim blInputDateTo As Boolean
Dim blInputMachine As Boolean
Dim blInputEqMake  As Boolean
Dim blInputEqType  As Boolean
Dim blInputPartMake  As Boolean
Dim blInputPart  As Boolean
Dim blInputEqSystem As Boolean

Validate_EMSR414 = False
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), False, blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate Then blInputDateFrom = True
   If mskDate(1).Text <> gConstMskDate Then blInputDateTo = True
   If Len(txtEqMake.Text) > 0 Then blInputEqMake = True
   If Len(txtEqType(0).Text) > 0 Then blInputEqType = True
   If (MskMachine.Text <> gConstMachineFormat8) Then
      If (MskMachine.Text <> gConstMachineFormat9) Then
         blInputMachine = True
      End If
   End If
   If Len(txtPartMake.Text) > 0 Then blInputPartMake = True
   If Len(txtPart.Text) > 0 Then blInputPart = True
   If Len(txtEqSystemCode.Text) > 0 Then blInputEqSystem = True
   
   
   If blInputDateFrom = False Then
      If blInputDateTo = False Then
         If blInputEqType = False Then
            If blInputEqMake = False Then
               If blInputMachine = False Then
                  If blInputPartMake = False Then
                     If blInputPart = False Then
                        If blInputEqSystem = False Then
                            'Need minimum 1 condition
                            Call GetResMsg(0, GetMsg(Missing_Data, lblMskDate(0).Caption & " หรือ " & lblEqMake.Caption & " หรือ " & lblEqType(0).Caption & " หรือ " & lblMskMachine.Caption & " หรือ " & lblPartMake.Caption & " หรือ " & lblPart.Caption & " หรือ " & lblEqSystem.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
                            GoTo BEFORE_EXIT
                        End If
                     End If
                  End If
               End If
            End If
         End If
      End If
   End If
   
   
   
   If Not Validate_Condition_Date_FromTo(False) Then GoTo BEFORE_EXIT
   
   
   If Not Validate_Condition_EquipType(Trim$(txtEqType(0).Text), sRetEqTypeName, False, lblEqType(0).Caption) Then
      Me.Enabled = True
      If txtEqType(0).Enabled Then txtEqType(0).SetFocus
      GoTo BEFORE_EXIT
   Else
      txtEqTypeDesc(0).Text = sRetEqTypeName
   End If
   
   If (txtEqType(1).Text = "") Then
      If Not (txtEqType(0).Text = "") Then
         txtEqType(1).Text = txtEqType(0).Text
      End If
   End If
   
   If Not Validate_Condition_EQMake(Trim$(txtEqMake.Text), sRetEQMakeName, False, "รหัสยี่ห้อ") Then
      Me.Enabled = True
      If txtEqMake.Enabled Then txtEqMake.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtEqMakeName.Text = sRetEQMakeName
   End If
   
'   If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1)) Then GoTo BEFORE_EXIT
   
   If Not Validate_Condition_EquipType(txtEqType(0).Text, sRetEqTypeName, False, lblEqType(0).Caption) Then
      Me.Enabled = True
      If txtEqType(0).Enabled Then
         txtEqType(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(sRetEqTypeName) <> 0 Then
      txtEqTypeDesc(0).Text = sRetEqTypeName
   End If
   
   If Not Validate_Condition_Machine(MskMachine.Text, False, lblMskMachine.Caption, sRetDohID) Then
      Me.Enabled = True
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskMachine.tag = sRetDohID
   End If
   
   
   If Not Validate_Condition_PartMake(Trim$(txtPartMake.Text), sRetPartMakeCode, sRetPartMakeName, False, "ยี่ห้อ") Then
      Me.Enabled = True
      If txtPartMake.Enabled Then txtPartMake.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtPartMake.Text = sRetPartMakeCode
      txtPartMakeName.Text = sRetPartMakeName
   End If
   
   
   If Not Validate_Condition_Part(Trim$(txtPartMake.Text), Trim$(txtPart.Text), sRetPartMakeName, sRetPartName, False, "หมายเลขพัสดุ") Then
      Me.Enabled = True
      If txtPart.Enabled Then txtPart.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtPartMakeName.Text = sRetPartMakeName
      txtPartName.Text = sRetPartName
   End If
   
   If Len(txtMeter(0).Text) > 0 Then
      If Not Validate_Condition_Text(txtMeter(0).Text, False, lblMeter(0).Caption) Then
         Me.Enabled = True
         If txtMeter(0).Enabled Then txtMeter(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      If Len(txtMeter(1).Text) > 0 Then
         If Not Validate_Condition_Text(txtMeter(1).Text, False, lblMeter(1).Caption) Then
            Me.Enabled = True
            If txtMeter(1).Enabled Then txtMeter(1).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If val(txtMeter(0).Text) > val(txtMeter(1).Text) Then
            MsgBox GetMsg(Invalid_Data, lblMeter(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtMeter(0).Enabled Then txtMeter(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Else
         txtMeter(1).Text = txtMeter(0).Text
      End If
   Else
      If Len(txtMeter(1).Text) > 0 Then
         If Not Validate_Condition_Text(txtMeter(0).Text, True, lblMeter(0).Caption) Then
            Me.Enabled = True
            If txtMeter(0).Enabled Then txtMeter(0).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Len(txtEqSystemCode.Text) > 0 Then
      If Len(txtEqSystemCode.tag) = 0 Then
         If Not GetEqSystem(txtEqSystemCode.Text, sEqSystemID, sEqSystemName) Then
            GoTo BEFORE_EXIT
         End If
         
         txtEqSystemCode.tag = sEqSystemID
         txtEqSystemName.Text = sEqSystemName
      End If
   End If
   
   Validate_EMSR414 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR414")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR414", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMSR415() As Boolean
On Error GoTo ErrHandle
Dim sRetEqTypeName As String
Dim pCode As String
Dim pSubCode As String
Dim sRetOrgID As String
Dim sRetOrgName As String
   
Dim sRetEQMakeName As String

Validate_EMSR415 = False

   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), False, blnIsFocusFrom) Then
      mLock.UnlockUI
      If blnIsFocusFrom Then
         If mskORG(0).Enabled Then ' Fixed
            mskORG(0).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtEqType(0).Text <> "" Then
      If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), , blnIsFocusFrom) Then
         mLock.UnlockUI
            If blnIsFocusFrom Then
               If txtEqType(0).Enabled Then ' Fixed
                  txtEqType(0).SetFocus
               End If
            End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Condition_YearMonth_FromTo(True) Then GoTo BEFORE_EXIT

Validate_EMSR415 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR415")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR415", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR416() As Boolean
On Error GoTo ErrHandle
   Validate_EMSR416 = False
   Dim sRetEqTypeName As String
   Dim pCode As String
   Dim pSubCode As String
   Dim sRetOrgID As String
   Dim sRetOrgName As String
   
   If Not Validate_Condition_EquipType(Trim$(txtEqType(0).Text), sRetEqTypeName, False, lblEqType(0).Caption) Then
      Me.Enabled = True
      If txtEqType(0).Enabled Then txtEqType(0).SetFocus
      GoTo BEFORE_EXIT
   Else
      txtEqTypeDesc(0).Text = sRetEqTypeName
   End If
   

      If Not Validate_Condition_Org(pCode, pSubCode, mskORG(0).Text, sRetOrgID, sRetOrgName, False, lblOrg(0).Caption) Then
         Me.Enabled = True
         If mskORG(0).Enabled Then mskORG(0).SetFocus
         GoTo BEFORE_EXIT
      Else
         mskORG(0).Text = pCode & "-" & pSubCode
         mskORG(0).tag = sRetOrgID
         txtOrgDesc(0).Text = sRetOrgName
      End If


   If Not Validate_Condition_Machine(MskMachine.Text, False, lblMskMachine.Caption, sRetOrgID) Then
      Me.Enabled = True
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskMachine.tag = sRetOrgID
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "วันที่ใบเบิก จาก", , False) Then
      Me.Enabled = True
      If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(1).Text, False, , "วันที่ใบเบิก ถึง", , False) Then
      Me.Enabled = True
      If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
      If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "จากวันที่", "ถึงวันที่") Then
         Me.Enabled = True
         If mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
            GoTo BEFORE_EXIT
         End If
   End If
      
   Validate_EMSR416 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR415")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR415", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR511() As Boolean
On Error GoTo ErrHandle
Dim sRetDohID As String

Validate_EMSR511 = False
   
   If Not Validate_Condition_Machine(MskMachine.Text, True, lblMskMachine.Caption, sRetDohID) Then
      Me.Enabled = True
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskMachine.tag = sRetDohID
   End If

Validate_EMSR511 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR511")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR511", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMSR512() As Boolean
On Error GoTo ErrHandle

   Validate_EMSR512 = False
   
   If Len(txtBudgetYear.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblBudgetYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtBudgetYear.Enabled Then
         GoTo BEFORE_EXIT
      End If
   ElseIf Len(txtBudgetYear.Text) <> 4 Then
      MsgBox GetMsg(Invalid_Data, lblBudgetYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtBudgetYear.Enabled Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType(0), txtEqType(1), txtEqTypeDesc(0), txtEqTypeDesc(1), False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskORG(0), mskORG(1), txtOrgDesc(0), txtOrgDesc(1), False) Then
      GoTo BEFORE_EXIT
   End If

   Validate_EMSR512 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMSR512")
   err.Raise gErrhandler.LastErrNo, "Validate_EMSR512", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS510() As Boolean
On Error GoTo ErrHandle
Dim index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String
Dim IsFromSetFocus As Boolean

Validate_EMS510 = False

   If Not Validate_Year(txtYear_510, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_510.Enabled Then txtYear_510.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrg_510(0), mskOrg_510(1), txtOrgDesc_510(0), txtOrgDesc_510(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrg_510(0).Enabled Then mskOrg_510(0).SetFocus
      Else
         If mskOrg_510(1).Enabled Then mskOrg_510(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

Validate_EMS510 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS510")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS510", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS509() As Boolean
On Error GoTo ErrHandle
Dim index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String
Dim IsFromSetFocus As Boolean

Validate_EMS509 = False

   If Not Validate_Year(txtYear_509, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_509.Enabled Then txtYear_509.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_EQ_Type_Code_FromTo(txtEq_Type_509(0), txtEq_Type_509(1), txtDescEq_Type_509(0), txtDescEq_Type_509(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If txtEq_Type_509(0).Enabled Then txtEq_Type_509(0).SetFocus
      Else
         If txtEq_Type_509(1).Enabled Then txtEq_Type_509(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If


Validate_EMS509 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS509")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS509", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS505_506() As Boolean
On Error GoTo ErrHandle
Dim index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String
Dim sCaption_From As String, sCaption_To As String
Dim IsFromSetFocus As Boolean

Validate_EMS505_506 = False

   If Not OptType(0).value And Not OptType(1).value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "แบ่งตาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If OptType(0).Enabled Then OptType(0).SetFocus
      GoTo BEFORE_EXIT
   End If


   If Not Validate_Year(txtYear_505, True) Then
      mLock.UnlockUI
      If txtYear_505.Enabled Then txtYear_505.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sCaption_From = lblOrgFrom.Caption & "จาก"
   sCaption_To = lblOrgFrom.Caption & "ถึง"
   
   
   If Not Global_Validate_OrgCode_FromTo(mskOrg_505(0), mskOrg_505(1), txtOrgDesc_505(0), txtOrgDesc_505(1), False, IsFromSetFocus, sCaption_From, sCaption_To) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrg_505(0).Enabled Then mskOrg_505(0).SetFocus
      Else
         If mskOrg_505(1).Enabled Then mskOrg_505(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType_505(0), txtEqType_505(1), txtEqTypeDesc_505(0), txtEqTypeDesc_505(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If txtEqType_505(0).Enabled Then txtEqType_505(0).SetFocus
      Else
         If txtEqType_505(1).Enabled Then txtEqType_505(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
 
Validate_EMS505_506 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS505_506")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS505_506", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS503_504() As Boolean
On Error GoTo ErrHandle
Dim index As Long
Dim sMsg As String
Dim sCaption_From As String, sCaption_To As String
Dim sOrgCode As String, sOrgSubCode As String
Dim IsFromSetFocus As Boolean

Validate_EMS503_504 = False

   If Not OptType_503(0).value And Not OptType_503(1).value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "แบ่งตาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If OptType_503(0).Enabled Then OptType_503(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If Not OptRepair_503(0).Value And Not OptRepair_503(1).Value Then
'         Call GetResMsg(0, GetMsg(Reguire_OptionButton, "แบ่งตาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If OptRepair_503(0).Enabled Then OptRepair_503(0).SetFocus
'         GoTo BEFORE_EXIT
'   End If

   If Not Validate_Year(txtYear_503, True) Then
      mLock.UnlockUI
      If txtYear_503.Enabled Then txtYear_503.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sCaption_From = lblOrgFrom_503.Caption & "จาก"
   sCaption_To = lblOrgFrom_503.Caption & "ถึง"
   
   If Not Global_Validate_OrgCode_FromTo(mskOrg_503(0), mskOrg_503(1), txtOrgDesc_503(0), txtOrgDesc_503(1), False, IsFromSetFocus, sCaption_From, sCaption_To) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrg_503(0).Enabled Then mskOrg_503(0).SetFocus
      Else
         If mskOrg_503(1).Enabled Then mskOrg_503(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   If Not Global_Validate_EQ_Type_Code_FromTo(txtEqType_503(0), txtEqType_503(1), txtEqTypeDesc_503(0), txtEqTypeDesc_503(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If txtEqType_503(0).Enabled Then txtEqType_503(0).SetFocus
      Else
         If txtEqType_503(1).Enabled Then txtEqType_503(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
 
Validate_EMS503_504 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS503_504")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS503_504", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS507_508() As Boolean
On Error GoTo ErrHandle
Dim index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String
Dim sCaption_From As String, sCaption_To As String
Dim IsFromSetFocus As Boolean

Validate_EMS507_508 = False

   If Not Validate_Year(txtYear_507, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_507.Enabled Then txtYear_507.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   sCaption_From = lblOrgFrom_507.Caption & "จาก"
   sCaption_To = lblOrgFrom_507.Caption & "ถึง"
   
   If Not Global_Validate_OrgCode_FromTo(mskOrg_507(0), mskOrg_507(1), txtOrgDesc_507(0), txtOrgDesc_507(1), False, IsFromSetFocus, sCaption_From, sCaption_To) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrg_507(0).Enabled Then mskOrg_507(0).SetFocus
      Else
         If mskOrg_507(1).Enabled Then mskOrg_507(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If


Validate_EMS507_508 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS507_508")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS507_508", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS502() As Boolean
On Error GoTo ErrHandle
Dim index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String
Dim IsFromSetFocus As Boolean

Validate_EMS502 = False

   If Not Validate_Year(txtYear_502, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_502.Enabled Then txtYear_502.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Global_Validate_OrgCode_FromTo(mskOrg_502(0), mskOrg_502(1), txtOrgDesc_502(0), txtOrgDesc_502(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrg_502(0).Enabled Then mskOrg_502(0).SetFocus
      Else
         If mskOrg_502(1).Enabled Then mskOrg_502(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

Validate_EMS502 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS502")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS510", gErrhandler.LastErrMsg
End Function

Private Function Validate_EMS501() As Boolean
On Error GoTo ErrHandle
Dim index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String
Dim IsFromSetFocus As Boolean

Validate_EMS501 = False

   If Not Validate_Year(txtYear_501, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_501.Enabled Then txtYear_501.SetFocus
      GoTo BEFORE_EXIT
   End If


   If Not Global_Validate_EQ_Type_Code_FromTo(txtEq_Type_501(0), txtEq_Type_501(1), txtDescEq_Type_501(0), txtDescEq_Type_501(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If txtEq_Type_501(0).Enabled Then txtEq_Type_501(0).SetFocus
      Else
         If txtEq_Type_501(1).Enabled Then txtEq_Type_501(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

Validate_EMS501 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS501")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS501", gErrhandler.LastErrMsg
End Function


Private Function Validate_OrgCode(mskORG As MaskEdBox, txtDesc_Org As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String

Validate_OrgCode = False

   If Not isRequire Then
     If mskORG.Text = gConstOrgAddressFormat Then
         Validate_OrgCode = True
         GoTo BEFORE_EXIT
     End If
   End If
   
   If mskORG.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(mskORG.Text, sOrgCode, sOrgSubCode)
      mskORG.Text = sOrgCode & "-" & sOrgSubCode
   End If
   
   If Not Validate_MskOrgAddress(mskORG, True, pCation) Then
      mLock.UnlockUI
      If mskORG.Enabled Then mskORG.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(mskORG, pCation, txtDesc_Org) Then
         mLock.UnlockUI
         If mskORG.Enabled Then mskORG.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

Validate_OrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Org_Address")
   err.Raise gErrhandler.LastErrNo, "Validate_Org_Address", gErrhandler.LastErrMsg
End Function

Private Function Validate_EQ_Typecode(txtEQ_TypeCode As SmartTextBox, txtDesc_EQ_TypeCode As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

Validate_EQ_Typecode = False

If Not isRequire Then
   If Trim$(txtEQ_TypeCode.Text) = "" Then
      Validate_EQ_Typecode = True
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtEQ_TypeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtEQ_TypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
   End If
End If

If Not Check_Type_machine(txtEQ_TypeCode, pCation) Then
   GoTo BEFORE_EXIT
Else
   If Not GetEQ_Type_Code(txtEQ_TypeCode, txtDesc_EQ_TypeCode, pCation) Then
      GoTo BEFORE_EXIT
   End If
End If

Validate_EQ_Typecode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EQ_TypeCode")
   err.Raise gErrhandler.LastErrNo, "Validate_EQ_TypeCode", gErrhandler.LastErrMsg
End Function

Private Function Check_Type_machine(txtEqType As SmartTextBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Type_machine = False
If Len(txtEqType.Text) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(txtEqType As SmartTextBox, txtDescEqType As SmartTextBox, ByVal pCation As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sEQ_Type As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

sEQ_Type = Trim$(txtEqType.Text)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipType"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescEqType.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME_EN")
txtDescEqType.Text = pData(0)

GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function



Private Sub cmdProgress_Click()
On Error GoTo ErrHandle
Dim sRetProgRepair As String
Dim sRetProgRepairName As String


   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not SelectProgressRepair(sRetProgRepair, sRetProgRepairName) Then GoTo BEFORE_EXIT
   
   If Len(sRetProgRepair) > 0 And Len(sRetProgRepairName) > 0 Then
      txtProgress.Text = sRetProgRepair
      txtProgressDesc.Text = sRetProgRepairName
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdProgress_Click")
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

'   Call SelectFile
'   DoEvents
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'   frmMain.lblScreenName.Caption = TITLE_NAME
   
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

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.FILTER = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   If Trim$(cmdDialog.FileName) <> "" Then
      txtToFile.Text = cmdDialog.FileName
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub




Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mScreenNo  'SCREENNO(MODULE_NAME)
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

Private Sub SETUI()
On Error GoTo ErrHandle
Dim i As Long

 COUNT_REP = fraReport.count

 fraMain.Top = CONST_FRA_MAIN_TOP
 fraMain.Left = CONST_FRA_MAIN_LEFT
 fraMain.Width = CONST_FRA_MAIN_WIDTH
 fraMain.Height = CONST_FRA_MAIN_HEIGHT
 
  
 fraCaption.Top = CONST_FRA_REPORT_NAME_TOP
 fraCaption.Left = CONST_FRA_REPORT_NAME_LEFT
 fraCaption.Width = CONST_FRA_REPORT_NAME_WIDTH
 fraCaption.Height = CONST_FRA_REPORT_NAME_HEIGHT
 
 fraFile.Top = CONST_FRA_FILE_TOP
 fraFile.Left = CONST_FRA_FILE_LEFT
 fraFile.Width = CONST_FRA_FILE_WIDTH
 fraFile.Height = CONST_FRA_FILE_HEIGHT
 
 fraPrint.Top = CONST_FRA_PRINT_TOP
 fraPrint.Left = CONST_FRA_PRINT_LEFT
 fraPrint.Width = CONST_FRA_PRINT_WIDTH
 fraPrint.Height = CONST_FRA_PRINT_HEIGHT
 fraPrint.BorderStyle = 0
 
 TreeReport.Top = CONST_TREE_TOP
 TreeReport.Left = CONST_TREE_LEFT
 TreeReport.Width = CONST_TREE_WIDTH
 TreeReport.Height = CONST_TREE_HEIGHT

 For i = 0 To COUNT_REP - 1
   fraReport(i).Top = CONST_FRA_CONDITION_TOP
   fraReport(i).Left = CONST_FRA_CONDITION_LEFT
   fraReport(i).Width = CONST_FRA_CONDITION_WIDTH
   fraReport(i).Height = CONST_FRA_CONDITION_HEIGHT
   fraReport(i).Visible = False
 Next

   fraReportCondition.Top = CONST_FRA_CONDITION_TOP
   fraReportCondition.Left = CONST_FRA_CONDITION_LEFT
   fraReportCondition.Width = CONST_FRA_CONDITION_WIDTH
   fraReportCondition.Height = CONST_FRA_CONDITION_HEIGHT


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenNo = SCREEN_ID & "-" & gCurrBudgetEquipType
   
   Call InitForm_Style(Me, True, True)
   Call SETUI
   Call LoadReport
   chkToFile.Enabled = False
   
   Call InitComboComponent(cboComponent, mStrComponent)
   Call InitComboFlagOwner(cboFlagOwner, mStrFlagOwner)
   Call InitComboMonth(cboMonth(0))
   Call InitComboMonth(cboMonth(1), True)
   Call InitMaskMachine(MskMachine)
   Call InitMaskMachine(mskDOH(0))
   Call InitMaskMachine(mskDOH(1))
   Call InitComboServiceType(cboServiceType, mStrFlagServiceType)
   Call InitComboServiceCar(cboServiceCar, mStrServiceCarID)
   Call InitComboServicePrivateType(cboServicePrivateType, mStrServicePrivateType)
   Call InitComboRepairType(cboRepairType, mStrRepairType)
   Call InitComboPlanRepairEq(cboPlanRepairEqStatus, mStrPlanRepairEq)
   
   cmdPrint.Enabled = False
   cmdPrintNotPreview.Enabled = False
   
   TreeReport.Nodes(1).Selected = True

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



Private Sub LoadReport()
On Error GoTo ErrHandle

   Dim i As Long
   
   For i = 0 To COUNT_REP - 1
      fraReport(i).Visible = False
   Next
   i = 0
   TreeReport.Nodes.Clear
   TreeReport.Nodes.Add , tvwFirst, "EMSR3", "รายงาน"
   
   With TreeReport
   i = 1
      .Nodes.Add "EMSR3", tvwChild, "EMSR302", i & ". รายงานสรุปใบเบิก-จ่ายอะไหล่"
      i = i + 1
      
      .Nodes.Add "EMSR3", tvwChild, "EMSR308", i & ". รายงานประวัติการบริการหล่อลื่น/ซ่อมบำรุง/ซ่อมปรับปรุงสภาพรายเครื่องจักรกล"
      i = i + 1
      
       .Nodes.Add "EMSR3", tvwChild, "EMSR313", i & ". รายงานแสดงข้อมูลพนักงานในศูนย์เครื่องจักรกล"
      i = i + 1
      
      .Nodes.Add "EMSR3", tvwChild, "EMSR314", i & ". รายงานแสดงมิเตอร์สะสมรายเครื่องจักรกล"
      
      .Nodes("EMSR3").Expanded = True
      
      i = 1
      .Nodes.Add , tvwFirst, "EMSR3_0", "รายงาน ระบบหล่อลื่น"
      '.Nodes.Add "EMSR3_0", tvwChild, "EMSR302", i & ". รายงานสรุปใบเบิก-จ่ายอะไหล่"
      'i = i + 1
      .Nodes.Add "EMSR3_0", tvwChild, "EMSR303", i & ". รายงานสรุปใบสั่งการบริการหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSR3_0", tvwChild, "EMSR304", i & ". รายงานสรุปค่าน้ำมันหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSR3_0", tvwChild, "EMSR307", i & ". รายงานเครื่องจักรกลที่ครบกำหนดบำรุงรักษาและบริการหล่อลื่น"
      i = i + 1
'      .Nodes.Add "EMSR3_0", tvwChild, "EMSR308", i & ". รายงานประวัติการบริการหล่อลื่น/ซ่อมบำรุง/ซ่อมปรับปรุงสภาพรายเครื่องจักรกล"
'      i = i + 1
      .Nodes.Add "EMSR3_0", tvwChild, "EMSR309", i & ". รายงานแสดงเครื่องจักรกล/ยานพาหนะที่เข้ารับบริการ"
      i = i + 1
      .Nodes.Add "EMSR3_0", tvwChild, "EMSR310", i & ". รายงานแสดงจำนวนเครื่องจักรกล/ยานพาหนะที่เข้ารับบริการหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSR3_0", tvwChild, "EMSR311", i & ". รายงานแสดงจำนวนครั้งที่รับบริการหล่อลื่นของเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "EMSR3_0", tvwChild, "EMSR312", i & ". รายงานเครื่องจักรกลที่ปิดงานโดยมีอุปสรรค"
      i = i + 1
'      .Nodes.Add "EMSR3_0", tvwChild, "EMSR313", i & ". รายงานแสดงข้อมูลพนักงานในหน่วยงาน"
'      i = i + 1
'      .Nodes.Add "EMSR3_0", tvwChild, "EMSR314", i & ". รายงานแสดงมิเตอร์สะสมรายเครื่องจักรกล"
      .Nodes.Add "EMSR3_0", tvwChild, "EMSR316", i & ". รายงานน้ำมันหล่อลื่นคงเหลือประจำงวด"
      i = i + 1
      .Nodes("EMSR3_0").Expanded = True
      
      'รายงาน ของ E4 ระบบ ซ่อมบำรุง
      i = 1
      .Nodes.Add , tvwFirst, "EMSR4_0", "รายงาน ระบบซ่อมบำรุง"
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR401", i & ". รายงานสรุปขอซ่อมเครื่องจักรกล/ ยานพาหนะ/ อุปกรณ์"
'      i = i + 1
'      .Nodes.Add "EMSR4_0", tvwChild, "EMSR403", i & ". รายงานสรุปใบส่งพัสดุ และโอนย้ายเครื่องจักรกล-ยานพาหนะเพื่อซ่อมบำรุง"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR404", i & ".  รายงานสรุปการจ้างซ่อมเอกชน"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR406", i & ".  รายงานสรุปความก้าวหน้าของการซ่อมเครื่องจักรกล/ อุปกรณ์ประจำวัน"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR407", i & ".  รายงานเครื่องจักรกลที่ครบกำหนดซ่อมบำรุง"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR409", i & ".  รายงานประเภทการซ่อมรายเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR410", i & ".  รายงานสรุปค่าใช้จ่ายในการบริหารเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR411", i & ". สรุปจำนวนเครื่องจักรกลที่เข้าซ่อม / ซ่อมเสร็จ"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR413", i & ". การเปลี่ยน Component/หมายเลขเครื่องยนต์"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR414", i & ". รายงานแสดงการใช้อะไหล่และข้อมูลเลขที่มิเตอร์"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR415", i & ". รายงานสรุปค่าใช้จ่ายในการบริหารเครื่องจักรกล รายเครื่องจักร"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR417", i & ". รายงานสรุปจำนวนการซ่อมแยกระบบ"
       
       .Nodes("EMSR4_0").Expanded = True
      
      
      'แบบฟอร์ม และ รายงาน ของ E5 ระบบ ซ่อมปรับปรุงสภาพ
'      .Nodes.Add , tvwFirst, "EMSF5_0", "เอกสาร ระบบซ่อมปรับปรุงสภาพ"
'      i = 1
'      .Nodes.Add "EMSF5_0", tvwChild, "EMSF501", i & ". แผนขอซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ S-4(แผน)"
'      i = i + 1
'      .Nodes.Add "EMSF5_0", tvwChild, "EMSF502", i & ". รายละเอียดประกอบแผนซ่อมปรับปรุงสภาพเครื่องจักรกล/ยานพาหนะ"
'      i = i + 1
'      .Nodes.Add "EMSF5_0", tvwChild, "EMSF503", i & ". แผนซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ ที่ได้รับการอนุมัติ"
'      i = i + 1
'      .Nodes.Add "EMSF5_0", tvwChild, "EMSF504", i & ". ผลซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ S-4(ผล)"
'      .Nodes("EMSF5_0").Expanded = True
      If gCurrBudgetEquipType = "F" Then
         i = 1
         .Nodes.Add , tvwFirst, "EMSR5_0", "รายงาน ระบบซ่อมปรับปรุงสภาพ"
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR501", i & ". รายงานสรุปแผนขอซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ แยกตามรหัสประเภทเครื่องจักรกล"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR502", i & ". รายงานสรุปแผนขอซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ แยกตามหน่วยงานต้นสังกัด"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR503", i & ".  รายงานสรุปแผนการซ่อมปรับปรุงสภาพที่ได้รับการอนุมัติ แยกตามหน่วยงานผู้ทำแผน"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR504", i & ".  รายงานสรุปแผนการซ่อมปรับปรุงสภาพที่ได้รับการอนุมัติ แยกตามหน่วยงานที่ซ่อม"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR505", i & ".  รายงานสรุปความคืบหน้าการซ่อมปรับปรุงสภาพ แยกตามหน่วยงานผู้ทำแผน"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR506", i & ".  รายงานสรุปความคืบหน้าการซ่อมปรับปรุงสภาพ แยกตามหน่วยงานที่ซ่อม"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR507", i & ".  รายงานสรุปจำนวนความคืบหน้าการซ่อมปรับปรุงสภาพ แยกตามหน่วยงานผู้ทำแผน"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR508", i & ". รายงานสรุปจำนวนความคืบหน้าการซ่อมปรับปรุงสภาพ แยกตามหน่วยงานที่ซ่อม"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR509", i & ". รายงานสรุปจำนวนเงินตามแผนซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ แยกตามรหัสเครื่องจักร"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR510", i & ". รายงานสรุปจำนวนเงินตามแผนซ่อมปรับปรุงสภาพเครื่องจักรกลและยานพาหนะ แยกตามหน่วยงานต้นสังกัด"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR511", i & ". รายงานประวัติการซ่อมปรับปรุงสภาพเครื่องจักรกลรายคัน"
         i = i + 1
         .Nodes.Add "EMSR5_0", tvwChild, "EMSR512", i & ". รายงานรายละเอียดประกอบการอนุมัติซ่อมปรับปรุงสภาพเครื่องจักรกล/ยานพาหนะ"
         .Nodes("EMSR5_0").Expanded = True
      End If
      
       Call SetTreePermission(mScreenNo, TreeReport, gCurrBudgetEquipType)
   
      
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = mID$(pData, 1, 3)
sOrgSubCode = mID$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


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
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSASc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSASc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

















































Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub



Private Sub MskMachine_Change()
On Error GoTo ErrHandle
   MskMachine.tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachine_Change")
   err.Raise gErrhandler.LastErrNo, "mskMachine_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskMachine_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskMachine)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachine_GotFocus")
   err.Raise gErrhandler.LastErrNo, "mskMachine_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskMachine_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sRetDohID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not Validate_Condition_Machine(Trim$(MskMachine.Text), False, lblMskMachine.Caption, sRetDohID) Then
         Me.Enabled = True
         If MskMachine.Enabled Then
            MskMachine.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      MskMachine.tag = sRetDohID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMachine_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDOH_Change(index As Integer)
On Error GoTo ErrHandle

   mskDOH(index).tag = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDOH_Change")
   err.Raise gErrhandler.LastErrNo, "mskMachine_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskDOH_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDOH(index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDOH_GotFocus")
   err.Raise gErrhandler.LastErrNo, "mskMachine_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskDOH_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   Dim sRetDohID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not Validate_Condition_Machine(Trim$(mskDOH(index).Text), False, lblDOH(index).Caption, sRetDohID) Then
         Me.Enabled = True
         If mskDOH(index).Enabled Then
            mskDOH(index).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      mskDOH(index).tag = sRetDohID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDOH_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_502_Change(index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_502(index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_502_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_502_GotFocus(index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_502(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_502_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_502_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMsg As String
If index = 0 Then
   sMsg = "หน่วยงานจาก"
Else
   sMsg = "หน่วยงานถึง"
End If

If KeyCode = vbKeyReturn Then
   If Not Global_Validate_OrgCode(mskOrg_502(index), txtOrgDesc_502(index), sMsg, False) Then GoTo BEFORE_EXIT
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_502_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_503_Change(index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_503(index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_503_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_503_GotFocus(index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_503(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_503_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_503_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMsg As String
If index = 0 Then
   sMsg = lblOrgFrom_503.Caption & "จาก"
Else
   sMsg = lblOrgFrom_503.Caption & "ถึง"
End If

If KeyCode = vbKeyReturn Then
   If Not Global_Validate_OrgCode(mskOrg_503(index), txtOrgDesc_503(index), sMsg, False) Then GoTo BEFORE_EXIT
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_503_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_505_Change(index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_505(index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_505_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_505_GotFocus(index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_505(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_505_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_505_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMsg As String
If index = 0 Then
   sMsg = lblOrgFrom.Caption & "จาก"
Else
   sMsg = lblOrgFrom.Caption & "ถึง"
End If

If KeyCode = vbKeyReturn Then
   If Not Global_Validate_OrgCode(mskOrg_505(index), txtOrgDesc_505(index), sMsg, False) Then GoTo BEFORE_EXIT
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_505_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_507_Change(index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_507(index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_507_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_507_GotFocus(index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_507(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_507_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_507_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMsg As String
If index = 0 Then
   sMsg = lblOrgFrom_507.Caption & "จาก"
Else
   sMsg = lblOrgFrom_507.Caption & "ถึง"
End If

If KeyCode = vbKeyReturn Then
   If Not Global_Validate_OrgCode(mskOrg_507(index), txtOrgDesc_507(index), sMsg, False) Then GoTo BEFORE_EXIT
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_507_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_510_Change(index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_510(index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_510_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_510_GotFocus(index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_510(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_510_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_510_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMsg As String
If index = 0 Then
   sMsg = "หน่วยงานจาก"
Else
   sMsg = "หน่วยงานถึง"
End If

If KeyCode = vbKeyReturn Then
   If Not Global_Validate_OrgCode(mskOrg_510(index), txtOrgDesc_510(index), sMsg, False) Then GoTo BEFORE_EXIT
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_510_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_Change(index As Integer)
On Error GoTo ErrHandle
   txtOrgDesc(index).Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   err.Raise gErrhandler.LastErrNo, "mskOrg_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskORG_GotFocus(index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskORG(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   err.Raise gErrhandler.LastErrNo, "mskOrg_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskORG_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
Dim temp_code As String
Dim temp_sub As String
Dim retOrgID As String
Dim retOrgName As String

   If Not mLock.LockUI Then
      Exit Sub
   End If


   If index = 0 Then
      If mskORG(1).Visible Then
         sMsg = "หน่วยงานจาก"
      Else
         sMsg = "หน่วยงาน"
      End If
   Else
      sMsg = "หน่วยงานถึง"
   End If
   
   
   If KeyCode = vbKeyReturn Then
      If Not Validate_Condition_Org(temp_code, temp_sub, Trim$(mskORG(index).Text), retOrgID, retOrgName, False, sMsg) Then
         Me.Enabled = True
         If mskORG(index).Enabled Then mskORG(index).SetFocus
         GoTo BEFORE_EXIT
      End If
      mskORG(index).Text = temp_code & "-" & temp_sub
      mskORG(index).tag = retOrgID
      txtOrgDesc(index).Text = retOrgName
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




Private Sub OptRepair_503_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "OptRepair_503_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptType_503_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "OptType_503_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optType_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "OptType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





Private Sub optType1_Click()
    If fraReportCondition.tag = "EMSR407" Then
      lblUnit.Caption = "ช.ม."
    ElseIf fraReportCondition.tag = "EMSR307" Then
      lblUnit.Caption = "%"
    End If
End Sub
Private Sub optType2_Click()
   If fraReportCondition.tag = "EMSR407" Then
     lblUnit.Caption = "วัน"
   ElseIf fraReportCondition.tag = "EMSR307" Then
     lblUnit.Caption = "%"
   End If
End Sub
Private Sub optType3_Click()
   If fraReportCondition.tag = "EMSR407" Then
      lblUnit.Caption = "กม."
   ElseIf fraReportCondition.tag = "EMSR307" Then
     lblUnit.Caption = "%"
   End If
End Sub

Private Sub treeReport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call TreeReportClick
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

Private Sub InitComboServicePrivateType(cbo As ComboBox, pServiceType() As String)
On Error GoTo ErrHandle

   cbo.Clear
   
   ReDim pServiceType(1) As String

   Call cbo.AddItem(FLAG_FOR_JOB_LUBRICATE_DESC, 0)
   Call cbo.AddItem(FLAG_FOR_JOB_REPAIR_DESC, 1)
   
   pServiceType(0) = FLAG_FOR_JOB_LUBRICATE_FLAG
   pServiceType(1) = FLAG_FOR_JOB_REPAIR_FLAG
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComboServicePrivateType")
   err.Raise gErrhandler.LastErrNo, "InitComboServicePrivateType", gErrhandler.LastErrMsg
End Sub

Private Sub InitComboPlanRepairEq(cbo As ComboBox, pPlanRepairEq() As String)
On Error GoTo ErrHandle

   cbo.Clear
   
   ReDim pPlanRepairEq(5) As String

   Call cbo.AddItem("รออนุมัติ", 0)
   Call cbo.AddItem("อนุมัติ", 1)
   Call cbo.AddItem("ไม่อนุมัติ", 2)
   Call cbo.AddItem("ยกเลิกอนุมัติ", 3)
   Call cbo.AddItem("ทั้งหมด", 4)
   
   pPlanRepairEq(0) = "W"
   pPlanRepairEq(1) = "A"
   pPlanRepairEq(2) = "D"
   pPlanRepairEq(3) = "C"
   pPlanRepairEq(4) = "X"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComboServicePrivateType")
   err.Raise gErrhandler.LastErrNo, "InitComboServicePrivateType", gErrhandler.LastErrMsg
End Sub

Private Sub InitComboRepairType(cbo As ComboBox, pRepairType() As RepairType)
On Error GoTo ErrHandle

   cbo.Clear
   
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim mRecordCount As Long
   Dim Rep_code As String
   Dim Rep_name As String
   Dim Rep_id As Long
   Dim Status As String
   Dim RecordCount As Long
   
   strServiceName = "E4_LstRepairType"
   strServiceOption = "1"
   

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   RecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pRepairType(0 To RecordCount) As RepairType
   For i = 1 To RecordCount

      lngRow = i - 1
      Status = SASDGetValue_Array(gSASc, lngSout, "STATUS", lngRow)
      If Status = FLAG_Y Then
         Rep_code = SASDGetValue_Array(gSASc, lngSout, "REPAIR_TYPE_CODE", lngRow)
         Rep_name = SASDGetValue_Array(gSASc, lngSout, "REPAIR_TYPE_NAME", lngRow)
         Rep_id = SASDGetValue_Array(gSASc, lngSout, "REPAIR_TYPE_ID", lngRow)
         
         '*******************ADD IN COMBO*******************
         If Len(Trim$(Rep_code)) > 0 And Len(Trim$(Rep_name)) > 0 Then
            cbo.AddItem (Rep_code & "     -     " & Rep_name)
            cbo.ItemData(cbo.NewIndex) = Rep_id
            pRepairType(cbo.NewIndex).RepairTypeID = Rep_id
            pRepairType(cbo.NewIndex).RepairTypeCode = Rep_code
            pRepairType(cbo.NewIndex).RepairTypeName = Rep_name
         End If
      End If
   Next i
   


BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InitComboRepairType")
   err.Raise gErrhandler.LastErrNo, "InitComboRepairType", gErrhandler.LastErrMsg
End Sub


Private Sub InitComboMonth(cbo As ComboBox, Optional InsertSpace As Boolean)
On Error GoTo ErrHandle
Dim i As Long
      
   cbo.Clear
   ReDim pMonth(11) As String
   
   If Not InsertSpace Then
      For i = 0 To 11
         Call cbo.AddItem(LongMonthTH(i + 1), i)
      Next i
   Else
      Call cbo.AddItem("", 0)
      For i = 1 To 12
         Call cbo.AddItem(LongMonthTH(i), i)
      Next i
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComboMonth")
   err.Raise gErrhandler.LastErrNo, "InitComboMonth", gErrhandler.LastErrMsg
End Sub

Private Function InitComboServiceCar(cbo As ComboBox, pStrCarID() As String) As Boolean
On Error GoTo ErrHandle
Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRecorCount As String
   Dim strServiceType As String
   Dim strDohNo As String
   Dim strDohId As String
   Dim RowCar As Long

   InitComboServiceCar = False
   
   strServiceName = "E3_LstLubricateCar"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "2") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecorCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim mServiceCarID(lngRecorCount) As String

   cbo.Clear
   RowCar = 0
   ReDim pStrCarID(lngRecorCount) As String
   For i = 1 To lngRecorCount
   
      lngRow = i - 1
      
      strDohId = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      strDohNo = Format_Machine(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow), True)
      strServiceType = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TYPE", lngRow)
'      If strServiceType = SEVICE_TYPE_CENTER_FLAG Then
''         mHaveServiceCenter = True
'      ElseIf strServiceType = SEVICE_TYPE_CAR_FLAG Then
'         mServiceCarID(lngRow) = strDohId
'         cboServiceCar.AddItem strDohNo
'      End If
      
      If strServiceType = SEVICE_TYPE_CAR_FLAG Then
         pStrCarID(RowCar) = strDohId
         cbo.AddItem strDohNo
         RowCar = RowCar + 1
      End If
      
   Next i
   
   If cbo.ListCount > 0 Then
      cbo.listindex = 0
   End If
   
   InitComboServiceCar = True


   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InitComboServiceCar")
   err.Raise gErrhandler.LastErrNo, "InitComboServiceCar", gErrhandler.LastErrMsg
End Function

Private Sub InitComboServiceType(cbo As ComboBox, pStrServiceType() As String)
On Error GoTo ErrHandle

   cbo.Clear
   ReDim pStrServiceType(4) As String
   
   Call cbo.AddItem(SEVICE_TYPE_CENTER_DESC, 0)
   Call cbo.AddItem(SEVICE_TYPE_CAR_DESC, 1)
   Call cbo.AddItem(SEVICE_TYPE_WARRANTY_DESC, 2)
   Call cbo.AddItem(SEVICE_TYPE_PRIVAT_DESC, 3)
   Call cbo.AddItem("ทั้งหมด", 4)
   
   pStrServiceType(0) = SEVICE_TYPE_CENTER_FLAG
   pStrServiceType(1) = SEVICE_TYPE_CAR_FLAG
   pStrServiceType(2) = SEVICE_TYPE_WARRANTY_FLAG
   pStrServiceType(3) = SEVICE_TYPE_PRIVATE_FLAG
   pStrServiceType(4) = "ALL"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComboServiceType")
   err.Raise gErrhandler.LastErrNo, "InitComboServiceType", gErrhandler.LastErrMsg
End Sub

Private Sub InitComboComponent(cbo As ComboBox, pJobType() As String)
On Error GoTo ErrHandle
   ReDim pJobType(3) As String
   cbo.Clear
   pJobType(0) = ""
   cbo.AddItem "ทั้งหมด"
   pJobType(1) = "Y"
   cbo.AddItem "Component ที่เปลี่ยนหมายเลขเครื่องยนต์"
   pJobType(2) = "N"
   cbo.AddItem "Component อื่นๆ"
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComponent")
   err.Raise gErrhandler.LastErrNo, "InitComponent", gErrhandler.LastErrMsg
End Sub

Private Sub InitComboJobType(cbo As ComboBox, pJobType() As String)
On Error GoTo ErrHandle

   ReDim pJobType(3) As String
   cbo.Clear
   
   pJobType(0) = FLAG_FOR_JOB_LUBRICATE_FLAG
   cbo.AddItem FLAG_FOR_JOB_LUBRICATE_DESC
   pJobType(1) = FLAG_FOR_JOB_REPAIR_FLAG
   cbo.AddItem FLAG_FOR_JOB_REPAIR_DESC
'   pFlag(2) = FLAG_FOR_JOB_OTHER_FLAG
'   pCbo.AddItem FLAG_FOR_JOB_OTHER_DESC
   pJobType(2) = "S"
   cbo.AddItem "Stock"
   pJobType(3) = FLAG_FOR_JOB_ALL_FLAG
   cbo.AddItem FLAG_FOR_JOB_ALL_DESC

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComboJobType")
   err.Raise gErrhandler.LastErrNo, "InitComboJobType", gErrhandler.LastErrMsg
End Sub


Private Sub InitComboFlagOwner(cbo As ComboBox, pFlag() As String)
On Error GoTo ErrHandle

   cbo.Clear
   
   ReDim pFlag(2) As String


   Call cbo.AddItem("", 0)
   Call cbo.AddItem("ใช่", 1)
   Call cbo.AddItem("ไม่ใช่", 2)
   
   pFlag(0) = ""
   pFlag(1) = FLAG_Y
   pFlag(2) = FLAG_N

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComboFlagOwner")
   err.Raise gErrhandler.LastErrNo, "InitComboFlagOwner", gErrhandler.LastErrMsg
End Sub

Private Sub TreeReportClick()
On Error GoTo ErrHandle
Dim i As Integer
Dim ReportName As String
   fraReportCondition.tag = TreeReport.SelectedItem.Key
'   Me.Enabled = True
   cmdPrint.Enabled = cBoolTag(TreeReport.SelectedItem.tag)
   cmdPrintNotPreview.Enabled = cBoolTag(TreeReport.SelectedItem.tag)
   'ซ่อน
   fraCondition.Visible = False
   For i = 0 To COUNT_REP - 1
      fraReport(i).Top = CONST_FRA_CONDITION_TOP
      fraReport(i).Visible = False
      fraReport(i).Caption = "เงื่อนไขในการออกรายงาน"
   Next
  
   Call ClearInput
   
   If InStr(1, fraReportCondition.tag, "_") = 0 Then 'Child node
      ReportName = TreeReport.Nodes.Item(TreeReport.SelectedItem.index).Text & "(" & fraReportCondition.tag & ")"
   Else 'Parent node
      ReportName = TreeReport.Nodes.Item(TreeReport.SelectedItem.index).Text
   End If
   txtReportName.Text = ReportName
   chkToFile.Enabled = True
   chkToFile.value = CHK_FALSE
   txtToFile.Text = ""
   'Set Screen Report
   Select Case fraReportCondition.tag
      Case "EMSR302"
         Call InitComboJobType(cboJobType, mStrFlagForJob)
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddDate(0, "วันที่ จาก")
         Call UI_AddDate(1, "ถึง")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล")
         Call UI_AddDocNo("เลขที่ใบเบิก พ.1-04", "P104")
         Call UI_AddJobType("ประเภทการใช้งาน", True)
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
         
      Case "EMSR303"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddDate(0, "วันที่ จาก", True)
         Call UI_AddDate(1, "ถึง")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล")
         Call UI_AddServiceType("ประเภทบริการ")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
         
      Case "EMSR304"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddDate(0, "วันที่ใบสั่งจ่ายน้ำมัน จาก")
         Call UI_AddDate(1, "ถึง")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล")
         Call UI_AddServiceType("ประเภทการให้บริการ", True)
         Call UI_AddServiceCar("รถบริการ", True)
         Call UI_RemoveServiceCar
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
         
      Case "EMSR307"
         fraReportCondition.Visible = True
         lblUnit.Caption = "%"
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddMachineType
         Call UI_AddDeadLine("เปอร์เซ็นต์ครบกำหนด", True)
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
         
      Case "EMSR308"
         Call InitCombo_FlagForJob(cboJobType, mStrFlagForJob)
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddDate(0, "วันที่แล้วเสร็จ จาก", True)
         Call UI_AddDate(1, "ถึง")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล", True)
         Call UI_AddJobType("หล่อลื่น/ซ่อม", True)
         Call UI_AddFlagForTrans("แสดงประวัติก่อนโอนเข้างานเงินทุน", True)
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskDate(0).SetFocus
         
      Case "EMSR309"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddDate(0, "วันที่แล้วเสร็จ จาก", True)
         Call UI_AddDate(1, "ถึง")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล")
         Call UI_AddServiceType("ประเภทใบสั่งบริการ")
         Call UI_AddServiceCar("รถบริการ", True)

         Call UI_RemoveServiceCar
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR310"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         Call UI_AddDate(0, "วันที่แล้วเสร็จ จาก", True)
         Call UI_AddDate(1, "ถึง")
         Call UI_AddAllORG("รวมศูนย์เครื่องจักรกล", True)
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR311"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddDate(0, "วันที่แล้วเสร็จ จาก", True)
         Call UI_AddDate(1, "ถึง")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR312"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddDate(0, "วันที่แล้วเสร็จ จาก", True)
         Call UI_AddDate(1, "ถึง")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR313"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR314"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 100)
         Call UI_AddMachine("หมายเลขเครื่องจักรกล", True)
         Call UI_AddYearMonth(0, "ประจำเดือน", True)
         mLock.UnlockUI
         MskMachine.SetFocus
         cboMonth(0).listindex = val(mID$(Left$(gCurrentDateTime, 10), 6, 2)) - 1 'Default Current Month
         txtYear(0).Text = Trim$(str$(val(mID$(Left$(gCurrentDateTime, 10), 1, 4)) + 543))
      Case "EMSR316"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 100)
         
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", False)
         Call UI_AddYearMonth(0, "ประจำเดือน", True)
         
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
         
         cboMonth(0).listindex = val(mID$(Left$(gCurrentDateTime, 10), 6, 2)) - 1 'Default Current Month
         txtYear(0).Text = Trim$(str$(val(mID$(Left$(gCurrentDateTime, 10), 1, 4)) + 543))

      Case "EMSR401"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง")
         Call UI_AddDate(0, "วันที่เข้าซ่อม จาก")
         Call UI_AddDate(1, "ถึง")
         Call UI_AddDocNo("เลขที่ พ.6-01", "P601")
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล", False)
         Call UI_AddFlagOwner("เก็บต้นสังกัด")
         Call UI_AddAllORG("ปิดงาน แบบยกเลิกการซ่อม", True)
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR403"
      Case "EMSR404"
         Call InitCombo_FlagForJob(cboJobType, mStrFlagForJob)
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง")
         Call UI_AddDate(0, "วันที่ EA2 จาก", True)
         Call UI_AddDate(1, "ถึง")
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล")
'         Call UI_AddServiceType("ประเภทการจ้าง")
         Call UI_AddJobType("ประเภทการจ้าง")
         Call UI_AddCompany("เอกชนผู้ซ่อม")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR406"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง")
         Call UI_AddDate(0, "วันที่ พ.6-03 จาก", True)
         Call UI_AddDate(1, "ถึง")
'         Call UI_AddProgress("รหัสความก้าวหน้า")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR407"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง", True)
         Call UI_AddMachineType
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddDeadLine("ระยะที่ใกล้ครบกำหนด", True)
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR409"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง")
         Call UI_AddDate(0, "วันที่ พ.6-01 จาก", True)
         Call UI_AddDate(1, "ถึง")
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddRepairType("ประเภทการซ่อม")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล", False)
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR410"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง")
         Call UI_AddYearMonth(0, "ประจำเดือน จาก", True)
         Call UI_AddYearMonth(1, "ถึง")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
         cboMonth(0).listindex = val(mID$(Left$(gCurrentDateTime, 10), 6, 2)) - 1 'Default Current Month
         txtYear(0).Text = Trim$(str$(val(mID$(Left$(gCurrentDateTime, 10), 1, 4)) + 543))
      Case "EMSR411"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง")
         Call UI_AddDate(0, "วันที่ พ.6-01 จาก", True)
         Call UI_AddDate(1, "ถึง")
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddRepairType("ประเภทการซ่อม")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR413"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", True)
         Call UI_AddOrg(1, "ถึง")
         Call UI_AddDate(0, "วันที่ พ.6-01 จาก")
         Call UI_AddDate(1, "ถึง")
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล")
         Call UI_AddJComponent("ประเภท Component ที่เปลียน")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
      Case "EMSR414"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล")
         Call UI_AddOrg(1, "ถึง")
         Call UI_AddDate(0, "วันที่ พ.6-01 จาก")
         Call UI_AddDate(1, "ถึง")
         Call UI_AddEqMake("รหัสยี่ห้อเครื่องจักรกล")
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddMachine("หมายเลขเครื่องจักรกล")
         Call UI_AddPartMake("รหัสยี่ห้อพัสดุ")
         Call UI_AddPart("หมายเลขพัสดุ")
         Call UI_AddMeter(0, "มิเตอร์ที่เข้าซ่อม จาก", , False)
         Call UI_AddMeter(1, "ถึง", , True)
         Call UI_AddEqSystem("รหัสระบบ", False)
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
         
      Case "EMSR415"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล")
         Call UI_AddOrg(1, "ถึง")
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล")
         Call UI_AddEQType(1, "ถึง")
         Call UI_AddYearMonth(0, "ประจำเดือน จาก", True)
         Call UI_AddYearMonth(1, "ถึง")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         mskORG(0).SetFocus
         cboMonth(0).listindex = val(mID$(Left$(gCurrentDateTime, 10), 6, 2)) - 1 'Default Current Month
         txtYear(0).Text = Trim$(str$(val(mID$(Left$(gCurrentDateTime, 10), 1, 4)) + 543))
         
      Case "EMSR417"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล", False)
         Call UI_AddEqMake("รหัสยี่ห้อเครื่องจักรกล", False)
         Call UI_AddMakeModel(0, "รุ่น", False)
         Call UI_AddOrg(0, "ศูนย์ฯ ต้นสังกัด", False)
         Call UI_AddMachine("หมายเลขเครื่องจักรกล", False)
         Call UI_AddDate(0, "วันที่รับเบิก จาก")
         Call UI_AddDate(1, "ถึง")
         mLock.UnlockUI
         mskORG(0).Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         txtOrgDesc(0).Text = gUser.ORG_NAME
         txtEqType(0).SetFocus

      Case "EMSR501"
         fraReport(0).Visible = True
         mLock.UnlockUI
         
         txtYear_501.Text = gUser.Default_Budget_Year
         txtYear_501.SetFocus
         
      Case "EMSR502"
         fraReport(6).Visible = True
         mLock.UnlockUI
         
         txtYear_502.Text = gUser.Default_Budget_Year
         mskOrg_502(0).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgDesc_502(0).Text = gUser.ORG_NAME
         mskOrg_502(0).tag = gUser.ORG_ID
         txtYear_502.SetFocus
         
      Case "EMSR503", "EMSR504"
         fraReport(5).Visible = True
         If fraReportCondition.tag = "EMSR503" Then
            lblOrgFrom_503.Caption = "ศูนย์เครื่องจักรกล ผู้ทำแผน จาก"
         ElseIf fraReportCondition.tag = "EMSR504" Then
            lblOrgFrom_503.Caption = "ศูนย์เครื่องจักรกลที่ ซ่อมปรับปรุงสภาพ จาก"
         End If
         
         cboType_503.Clear
         cboType_503.AddItem "ซ่อมเอง"
         cboType_503.AddItem "หน่วยงานอื่นซ่อม"
         cboType_503.AddItem "ทั้งหมด"
         cboType_503.listindex = cboType_503.ListCount - 1
          txtYear_503.TabIndex = 0: mskOrg_503(0).TabIndex = 1: mskOrg_503(1).TabIndex = 2
          txtEqType_503(0).TabIndex = 3: txtEqType_503(1).TabIndex = 4: cboType_503.TabIndex = 5
          txtYear_503.Text = ""
          mskOrg_503(0).Text = gConstOrgAddressFormat
          mskOrg_503(1).Text = gConstOrgAddressFormat
          txtEqType_503(0).Text = "": txtEqType_503(1).Text = ""
          mLock.UnlockUI
          
          txtYear_503.Text = gUser.Default_Budget_Year
          mskOrg_503(0).Text = Format_Org(gUser.ORG_FULLCODE)
          txtOrgDesc_503(0).Text = gUser.ORG_NAME
          mskOrg_503(0).tag = gUser.ORG_ID
          
          txtYear_503.SetFocus
          
         
      Case "EMSR505", "EMSR506"
         fraReport(1).Visible = True
         If fraReportCondition.tag = "EMSR505" Then
            lblOrgFrom.Caption = "ศูนย์เครื่องจักรกล ผู้ทำแผน จาก"
         ElseIf fraReportCondition.tag = "EMSR506" Then
            lblOrgFrom.Caption = "ศูนย์เครื่องจักรกลที่ ซ่อมปรับปรุงสภาพ จาก"
         End If
          txtYear_505.TabIndex = 0: mskOrg_505(0).TabIndex = 1: mskOrg_505(1).TabIndex = 2
          txtEqType_505(0).TabIndex = 3: txtEqType_505(1).TabIndex = 4
          txtYear_505.Text = "": mskOrg_505(0).Text = gConstOrgAddressFormat: mskOrg_505(1).Text = gConstOrgAddressFormat
          txtEqType_505(0).Text = "": txtEqType_505(1).Text = ""
          mLock.UnlockUI
          
          txtYear_505.Text = gUser.Default_Budget_Year
          mskOrg_505(0).Text = Format_Org(gUser.ORG_FULLCODE)
          txtOrgDesc_505(0).Text = gUser.ORG_NAME
          mskOrg_505(0).tag = gUser.ORG_ID
          
          txtYear_505.SetFocus
          
      Case "EMSR507", "EMSR508"
         fraReport(2).Visible = True
         If fraReportCondition.tag = "EMSR507" Then
            lblOrgFrom_507.Caption = "ศูนย์เครื่องจักรกล ผู้ทำแผน จาก"
         ElseIf fraReportCondition.tag = "EMSR508" Then
            lblOrgFrom_507.Caption = "ศูนย์เครื่องจักรกลที่ ซ่อมปรับปรุงสภาพ จาก"
         End If
         txtYear_507.TabIndex = 0: mskOrg_507(0).TabIndex = 1: mskOrg_507(1).TabIndex = 2
         txtYear_507.Text = "": mskOrg_507(0).Text = gConstOrgAddressFormat: mskOrg_507(1).Text = gConstOrgAddressFormat
          mLock.UnlockUI
          
          txtYear_507.Text = gUser.Default_Budget_Year
          mskOrg_507(0).Text = Format_Org(gUser.ORG_FULLCODE)
          txtOrgDesc_507(0).Text = gUser.ORG_NAME
          mskOrg_507(0).tag = gUser.ORG_ID
          
          txtYear_507.SetFocus
          
       Case "EMSR509"
         fraReport(3).Visible = True
         txtYear_509.TabIndex = 0: txtEq_Type_509(0).TabIndex = 1: txtEq_Type_509(1).TabIndex = 2
         txtYear_509.Text = "": txtEq_Type_509(0).Text = "": txtEq_Type_509(1).Text = ""
          mLock.UnlockUI
          
          txtYear_509.Text = gUser.Default_Budget_Year
          
          txtYear_509.SetFocus
          
      Case "EMSR510"
         fraReport(4).Visible = True
         txtYear_510.TabIndex = 0: mskOrg_510(0).TabIndex = 1: mskOrg_510(1).TabIndex = 2
         txtYear_510.Text = "": mskOrg_510(0).Text = gConstOrgAddressFormat: mskOrg_510(1).Text = gConstOrgAddressFormat
          mLock.UnlockUI
          
          txtYear_510.Text = gUser.Default_Budget_Year
          mskOrg_510(0).Text = Format_Org(gUser.ORG_FULLCODE)
          txtOrgDesc_510(0).Text = gUser.ORG_NAME
          mskOrg_510(0).tag = gUser.ORG_ID
          
          txtYear_510.SetFocus
          
      Case "EMSR511"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddMachine("หมายเลขเครื่องจักรกล", True)
         mLock.UnlockUI
         If MskMachine.Enabled Then MskMachine.SetFocus
         
      Case "EMSR512"
         fraReportCondition.Visible = True
         Call UI_Initialize(50, 0)
         Call UI_AddBudgetYear("ปีงบประมาณ", True)
         Call UI_AddEQType(0, "รหัสประเภท เครื่องจักรกล", False)
         Call UI_AddEQType(1, "ถึง", False)
         Call UI_AddOrg(0, "ศูนย์เครื่องจักรกล", False)
         Call UI_AddOrg(1, "ถึง", False)
         Call UI_AddPlanRepairEqStatus("สถานะ", False)
         
         mLock.UnlockUI
         If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
         
      Case Else
         chkToFile.Enabled = False
         cmdPrint.Enabled = False
         cmdPrintNotPreview.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreeReportClick")
   err.Raise gErrhandler.LastErrNo, "TreeReportClick", gErrhandler.LastErrMsg
End Sub

Private Sub ClearInput()
On Error GoTo ErrHandle


   fraReportCondition.Visible = False
   fraReportCondition.Caption = "เงื่อนไขในการออกรายงาน"
   Call UI_RemoveDate(0)
   Call UI_RemoveDate(1)
   Call UI_RemoveEQType(0)
   Call UI_RemoveEQType(1)
   Call UI_RemoveMachine
   Call UI_RemoveOrg(0)
   Call UI_RemoveOrg(1)
   Call UI_RemoveYearMonth(0)
   Call UI_RemoveYearMonth(1)
   Call UI_RemoveRepairType
   Call UI_RemoveMachineType
   Call UI_RemoveDeadLine
   Call UI_RemoveProgress
   Call UI_RemoveCompany
   Call UI_RemoveServicePrivateType
   Call UI_RemoveFlagOwner
   Call UI_RemoveDocNo
   Call UI_RemoveJobType
   Call UI_RemovePart
   Call UI_RemovePartMake
   Call UI_RemoveMeter(0)
   Call UI_RemoveMeter(1)
   Call UI_RemoveEqMake
   Call UI_RemoveServiceCar
   Call UI_RemoveServiceType
   Call UI_RemoveFlagForTrans
   Call UI_RemoveAllOrg
   Call UI_RemoveCboComponent
   Call UI_RemoveEqSystem
   Call UI_RemoveBudgetYear
   Call UI_RemovePlanRepairEqStatus
   Call UI_RemoveMakeModel
   
   mEqMakeCode = ""
   mEqModelCode = ""
   
   txtReportName.Text = ""

 
'   If fraReportCondition.Tag <> "EMSR505" Then
'         txtYear_505.Text = ""
'         mskOrg_505(0).Text = "___-__"
'         mskOrg_505(1).Text = "___-__"
'         txtEqType_505(0).Text = ""
'         txtEqType_505(1).Text = ""
'   ElseIf fraReportCondition.Tag <> "EMSR506" Then
'         txtYear_505.Text = ""
'         mskOrg_505(0).Text = "___-__"
'         mskOrg_505(1).Text = "___-__"
'         txtEqType_505(0).Text = ""
'         txtEqType_505(1).Text = ""
'   End If

   If fraReportCondition.tag = "EMSR501" Then
      txtYear_501.Text = ""
      txtEq_Type_501(0).Text = ""
      txtEq_Type_501(1).Text = ""
   ElseIf fraReportCondition.tag = "EMSR502" Then
      txtYear_502.Text = ""
      mskOrg_502(0) = gConstOrgAddressFormat
      mskOrg_502(1) = gConstOrgAddressFormat
   ElseIf fraReportCondition.tag = "EMSR503" Or fraReportCondition.tag = "EMSR504" Then
      OptType_503(0).value = True
'      OptRepair_503(0).Value = True
      txtYear_503.Text = ""
      mskOrg_503(0) = gConstOrgAddressFormat
      mskOrg_503(1) = gConstOrgAddressFormat
      txtEqType_503(0).Text = ""
      txtEqType_503(1).Text = ""
   ElseIf fraReportCondition.tag = "EMSR505" Or fraReportCondition.tag = "EMSR506" Then
      OptType(0).value = True
      txtYear_505.Text = ""
      mskOrg_505(0) = gConstOrgAddressFormat
      mskOrg_505(1) = gConstOrgAddressFormat
      txtEqType_505(0).Text = ""
      txtEqType_505(1).Text = ""
   ElseIf fraReportCondition.tag = "EMSR507" Or fraReportCondition.tag = "EMSR508" Then
      txtYear_507.Text = ""
      mskOrg_507(0) = gConstOrgAddressFormat
      mskOrg_507(1) = gConstOrgAddressFormat
   ElseIf fraReportCondition.tag = "EMSR509" Then
      txtYear_509.Text = ""
      txtEq_Type_509(0).Text = ""
      txtEq_Type_509(1).Text = ""
   ElseIf fraReportCondition.tag = "EMSR510" Then
      txtYear_510.Text = ""
      mskOrg_510(0) = gConstOrgAddressFormat
      mskOrg_510(1) = gConstOrgAddressFormat
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearInput")
   err.Raise gErrhandler.LastErrNo, "ClearInput", gErrhandler.LastErrMsg
End Sub


Private Sub txtCompany_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCompany)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCompany_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtCompany_GotFocus", gErrhandler.LastErrMsg
End Sub



Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDocNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtDocNo_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = vbKeyReturn Then

      If lblDocNo.tag = "P104" Then
         If Not Validate_Condition_P104(Trim$(txtDocNo.Text), False, lblDocNo.Caption) Then GoTo BEFORE_EXIT
      ElseIf lblDocNo.tag = "P601" Then
         If Not Validate_Condition_P601(Trim$(txtDocNo.Text), False, lblDocNo.Caption) Then GoTo BEFORE_EXIT
      End If

   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_501_Change(index As Integer)
On Error GoTo ErrHandle

txtDescEq_Type_501(index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_501_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_501_GotFocus(index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_Type_501(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_501_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_501_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sMsgCaption As String

If index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Not Global_Validate_EQ_TypeCode(txtEq_Type_501(index), txtDescEq_Type_501(index), sMsgCaption, False) Then GoTo BEFORE_EXIT
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_501_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_509_Change(index As Integer)
On Error GoTo ErrHandle

txtDescEq_Type_509(index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_509_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_509_GotFocus(index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_Type_509(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_509_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEq_Type_509_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMsgCaption As String

If index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Not Global_Validate_EQ_TypeCode(txtEq_Type_509(index), txtDescEq_Type_509(index), sMsgCaption, False) Then GoTo BEFORE_EXIT
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_509_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqMake_Change()
On Error GoTo ErrHandle
   txtEqMakeName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqMake_Change")
   err.Raise gErrhandler.LastErrNo, "txtEqMake_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtEqMake_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEqMake)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqMake_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtEqMake_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Condition_EQMake(ByVal sEQ_makeCode As String, retEqMakeName As String, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
   Validate_Condition_EQMake = False
   
   
   If Len(sEQ_makeCode) = 0 Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         Validate_Condition_EQMake = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(sEQ_makeCode) <> 3 Then
      MsgBox GetMsg(Invalid_Data, pCaption & " [ตัวเลข 3 หลัก]"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", sEQ_makeCode) Then GoTo BEFORE_EXIT

   
   mServiceName = "E1_GetEquipMake"
   If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   retEqMakeName = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
   
   
   Validate_Condition_EQMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_EQMake")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_EQMake", gErrhandler.LastErrMsg
End Function

Private Sub txtEqMake_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sRetEQMakeName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not Validate_Condition_EQMake(Trim$(txtEqMake.Text), sRetEQMakeName, False, lblEqMake.Caption) Then GoTo BEFORE_EXIT
      txtEqMakeName.Text = sRetEQMakeName
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqMake_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqSystemCode_Change()
On Error GoTo ErrHandle
   
   txtEqSystemCode.tag = ""
   txtEqSystemName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqSystemCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqSystemCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim mEqSystemID As String
   Dim mEqSystemName As String
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEqSystem(txtEqSystemCode.Text, mEqSystemID, mEqSystemName) Then
      GoTo BEFORE_EXIT
   End If
   
   txtEqSystemCode.tag = mEqSystemID
   txtEqSystemName.Text = mEqSystemName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqSystemCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_503_Change(index As Integer)
On Error GoTo ErrHandle

txtEqTypeDesc_503(index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_503_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_503_GotFocus(index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEqType_503(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_503_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_503_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sMsgCaption As String

If index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Not Global_Validate_EQ_TypeCode(txtEqType_503(index), txtEqTypeDesc_503(index), sMsgCaption, False) Then GoTo BEFORE_EXIT
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_503_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_505_Change(index As Integer)
On Error GoTo ErrHandle

txtEqTypeDesc_505(index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_505_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_505_GotFocus(index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEqType_505(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_505_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_505_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sMsgCaption As String

If index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Not Global_Validate_EQ_TypeCode(txtEqType_505(index), txtEqTypeDesc_505(index), sMsgCaption, False) Then GoTo BEFORE_EXIT
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_505_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_Change(index As Integer)
On Error GoTo ErrHandle

   txtEqTypeDesc(index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_Change")
   err.Raise gErrhandler.LastErrNo, "txtEqType_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtEqType_GotFocus(index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEqType(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtEqType_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Condition_EquipType(ByVal sEQTypeCode As String, retEQTypeName As String, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngCode As Long
   Dim strMsg As String
   Dim strServiceName As String

   Validate_Condition_EquipType = False
   
   
   If Len(sEQTypeCode) = 0 Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         Validate_Condition_EquipType = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   strServiceName = "E1_GetEquipType"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE", sEQTypeCode) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call SASDGet_Return(gSASc, lngSout, lngCode, strMsg)
   
   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   retEQTypeName = SASDGetValue(gSASc, lngSout, "EQ_TYPE_NAME")
   
   Validate_Condition_EquipType = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_EquipType")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_EquipType", gErrhandler.LastErrMsg
End Function



Private Sub txtEqType_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   Dim sRetEqTypeName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If Not Validate_Condition_EquipType(Trim$(txtEqType(index).Text), sRetEqTypeName, False, lblEqType(index).Caption) Then
         Me.Enabled = True
         If txtEqType(index).Enabled Then txtEqType(index).SetFocus
         GoTo BEFORE_EXIT
      End If
      txtEqTypeDesc(index).Text = sRetEqTypeName
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMeter_GotFocus(index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMeter(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMeter_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtMeter_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtPart_Change()
On Error GoTo ErrHandle
   mPartID = ""
   txtPartName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_Change")
   err.Raise gErrhandler.LastErrNo, "txtPart_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtPart_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPart)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtPart_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Condition_Part(ByVal sPartMakeCode As String, ByVal sPartCode As String, ByRef sRetMakeName As String, ByRef sRetPartName As String, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sData As String
   Dim strServiceName As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long

   Validate_Condition_Part = False
   
   
   If Len(sPartCode) = 0 Then
      If isRequire Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Validate_Condition_Part = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   strServiceName = "E8_SrhPart"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "MAKE_CODE", sPartMakeCode) Then GoTo BEFORE_EXIT
   If Trim$(mPartID) <> "" Then
      If Not modUtil.SASDAddVar(gSASc, lngSin, "PART_ID", Trim$(mPartID)) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, lngSin, "PART_CODE", sPartCode) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "PART_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "PART_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "PART_TYPE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "MAKE_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "SRH_TYPE", "A") Then GoTo BEFORE_EXIT
   

   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , pCaption) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
   aString(CONST_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
   aString(CONST_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
   aString(CONST_PART_TYPE_CODE) = SASDGetValue(gSASc, lngSout, "PART_TYPE_CODE")
   aString(CONST_PART_TYPE_NAME) = SASDGetValue(gSASc, lngSout, "PART_TYPE_NAME")
   aString(CONST_UNIT_CODE) = SASDGetValue(gSASc, lngSout, "UNIT_CIDE")
   aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(CONST_MAKE_ID) = SASDGetValue(gSASc, lngSout, "MAKE_ID")
   aString(CONST_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
   aString(CONST_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
   aString(CONST_PART_SIZE) = SASDGetValue(gSASc, lngSout, "PART_SIZE")
   aString(CONST_PART_MODEL) = SASDGetValue(gSASc, lngSout, "PART_MODEL")
   aString(CONST_REMARK) = SASDGetValue(gSASc, lngSout, "REMARK")
   aString(CONST_STATUS) = SASDGetValue(gSASc, lngSout, "STATUS")
   
   
   If lngRowCount > 0 Then
   
      pData(CONST_PART_ID) = GetParam(aString(CONST_PART_ID), aStart(CONST_PART_ID), aEof(CONST_PART_ID))
      pData(CONST_PART_CODE) = GetParam(aString(CONST_PART_CODE), aStart(CONST_PART_CODE), aEof(CONST_PART_CODE))
      pData(CONST_PART_NAME) = GetParam(aString(CONST_PART_NAME), aStart(CONST_PART_NAME), aEof(CONST_PART_NAME))
      pData(CONST_MAKE_ID) = GetParam(aString(CONST_MAKE_ID), aStart(CONST_MAKE_ID), aEof(CONST_MAKE_ID))
      pData(CONST_MAKE_CODE) = GetParam(aString(CONST_MAKE_CODE), aStart(CONST_MAKE_CODE), aEof(CONST_MAKE_CODE))
      pData(CONST_MAKE_NAME) = GetParam(aString(CONST_MAKE_NAME), aStart(CONST_MAKE_NAME), aEof(CONST_MAKE_NAME))

   
      txtPartMake.Text = pData(CONST_MAKE_CODE)
      mMakeID = pData(CONST_MAKE_ID)
      txtPartMakeName.Text = pData(CONST_MAKE_NAME)
      txtPart.Text = pData(CONST_PART_CODE)
      mPartID = pData(CONST_PART_ID)
      txtPartName.Text = pData(CONST_PART_NAME)
      
      sRetPartName = pData(CONST_PART_NAME)
      sRetMakeName = pData(CONST_MAKE_NAME)
   End If
   
   Validate_Condition_Part = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_Part")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_Part", gErrhandler.LastErrMsg
End Function

Private Sub txtPart_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sRetPartName As String
Dim sRetPartMakeName As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not Validate_Condition_Part(Trim$(txtPartMake.Text), Trim$(txtPart.Text), sRetPartMakeName, sRetPartName, False, lblPart.Caption) Then GoTo BEFORE_EXIT
      txtPartMakeName.Text = sRetPartMakeName
      txtPartName.Text = sRetPartName
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartMake_Change()
On Error GoTo ErrHandle
   mMakeID = ""
   txtPartMakeName.Text = ""
   txtPart.Text = ""
   mPartID = ""
   txtPartName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartMake_Change")
   err.Raise gErrhandler.LastErrNo, "txtPartMake_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtPartMake_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPartMake)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartMake_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtPartMake_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Condition_PartMake(ByVal sPartMakeCode As String, sRetMakeCode As String, sRetMakeName As String, isRequire As Boolean, pCaption As String) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sData As String
   Dim strServiceName As String

   Validate_Condition_PartMake = False
   
   
   If Len(sPartMakeCode) = 0 Then
      If isRequire Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Validate_Condition_PartMake = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   strServiceName = "E6_LstMake"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "MAKE_CODE", sPartMakeCode) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "MAKE_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   

   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , pCaption) Then
      GoTo BEFORE_EXIT
   End If
   
   mMakeID = Replace(gSASc.SASDGetValue(lngSout, "MAKE_ID"), "|", "")
   sRetMakeCode = Replace(gSASc.SASDGetValue(lngSout, "MAKE_CODE"), "|", "")
   sRetMakeName = Replace(gSASc.SASDGetValue(lngSout, "MAKE_NAME"), "|", "")
   
   Validate_Condition_PartMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_PartMake")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_PartMake", gErrhandler.LastErrMsg
End Function

Private Sub txtPartMake_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sRetPartMakeCode As String
Dim sRetPartMakeName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If KeyCode = vbKeyReturn Then

      If Not Validate_Condition_PartMake(Trim$(txtPartMake.Text), sRetPartMakeCode, sRetPartMakeName, False, lblPartMake.Caption) Then
         GoTo BEFORE_EXIT
      End If
      txtPartMake.Text = sRetPartMakeCode
      txtPartMakeName.Text = sRetPartMakeName

   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartMake_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtProgress_Change()
On Error GoTo ErrHandle
   txtProgressDesc.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtProgress_Change")
   err.Raise gErrhandler.LastErrNo, "txtProgress_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtProgress_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtProgress)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtProgress_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtProgress_GotFocus", gErrhandler.LastErrMsg
End Sub


Private Function Validate_Condition_Progress(ByVal sProgressID As String, sRetProgressDesc As String, ByVal isRequire As Boolean, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   Validate_Condition_Progress = False
   
   
   If Len(sProgressID) = 0 Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         Validate_Condition_Progress = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   strServiceName = "E4_GetProgRepair"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSASc, lngSin, "PROG_REPAIR_CODE", sProgressID) Then
      GoTo BEFORE_EXIT
   End If
   

   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , pCaption) Then
      GoTo BEFORE_EXIT
   End If

   sProgressID = gSASc.SASDGetValue(lngSout, "PROG_REPAIR_CODE")
   sRetProgressDesc = gSASc.SASDGetValue(lngSout, "PROG_REPAIR_NAME")
   
   Validate_Condition_Progress = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Condition_Progress")
   err.Raise gErrhandler.LastErrNo, "Validate_Condition_Progress", gErrhandler.LastErrMsg
End Function


Private Sub txtProgress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sRetProgressDesc As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      
      If Not Validate_Condition_Progress(Trim$(txtProgress.Text), sRetProgressDesc, False, lblProgress.Caption) Then GoTo BEFORE_EXIT
      txtProgressDesc.Text = sRetProgressDesc
   
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtProgress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUnit_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtUnit)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUnit_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtUnit_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_501_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_501)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_501_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_502_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_502)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_502_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_503_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_503)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_503_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_505_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_505)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_505_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_507_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_507)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_507_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_509_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_509)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_509_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_510_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_510)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_510_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub











Private Sub UI_SetTabIndex(ctrl As control)
On Error GoTo ErrHandle

      ctrl.TabIndex = mTabIndex
      mTabIndex = mTabIndex + 1

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "UI_SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddControl(ctrl As control, Optional blNewRow As Boolean = True, Optional pCaption As String, Optional OffsetX As Double = 0, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
Dim L As Long
   
   ctrl.Top = mCurY
   ctrl.Left = mCurX + OffsetX
   ctrl.Visible = True
   Call UI_SetTabIndex(ctrl)
   
   If blNewRow = True Then
      mCurX = mStartX
      mCurY = mCurY + ctrl.Height + 100
   Else
      mCurX = mCurX + ctrl.Width + 30
   End If
   
   If Len(pCaption) > 0 Then
      ctrl.Caption = pCaption
   End If
   
   If TypeOf ctrl Is Label Then
      If isRequire = True Then
         ctrl.ForeColor = CONST_COLOR_BLUE
      Else
         ctrl.ForeColor = CONST_COLOR_BLACK
      End If
   End If
      
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddControl")
   err.Raise gErrhandler.LastErrNo, "UI_AddControl", gErrhandler.LastErrMsg
End Sub

Private Sub UI_RemoveControl(ctrl As control)
   ctrl.Visible = False
End Sub

Private Sub UI_Initialize(Optional ByVal pStartY As Double = 0, Optional pStartX As Double = 0)
On Error GoTo ErrHandle
   
   mStartY = CONST_CTRL_TOP + pStartY
   mStartX = CONST_CTRL_LEFT + pStartX
   
   mCurY = CONST_CTRL_TOP + pStartY
   mCurX = CONST_CTRL_LEFT + pStartX
   
   mTabIndex = 0
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_Initialize")
   err.Raise gErrhandler.LastErrNo, "UI_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddMakeModel(index As Long, pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      txtEqModelCode.tag = ""
      Call UI_AddControl(lblEqModel, False, pCaption, , isRequire)
      Call UI_AddControl(txtEqModelCode, False)
      Call UI_AddControl(cmdEqModel, False)
      Call UI_AddControl(txtEqModelName, True)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddOrg")
   err.Raise gErrhandler.LastErrNo, "UI_AddOrg", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddOrg(index As Long, pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      mskORG(index).tag = ""
      Call UI_AddControl(lblOrg(index), False, pCaption, , isRequire)
      Call UI_AddControl(mskORG(index), False)
      Call UI_AddControl(cmdFindOrg(index), False)
      Call UI_AddControl(txtOrgDesc(index), True)
      mskORG(index) = gConstOrgAddressFormat
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddOrg")
   err.Raise gErrhandler.LastErrNo, "UI_AddOrg", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveOrg(index As Long)
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblOrg(index))
      Call UI_RemoveControl(mskORG(index))
      Call UI_RemoveControl(cmdFindOrg(index))
      Call UI_RemoveControl(txtOrgDesc(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveOrg")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveOrg", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddYearMonth(index As Long, pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      
      Call UI_AddControl(lblMonth(index), False, pCaption, , isRequire)
      Call UI_AddControl(cboMonth(index), False)
      Call UI_AddControl(lblYear(index), False, , , isRequire)
      Call UI_AddControl(txtYear(index), True)
      cboMonth(index).listindex = -1
      txtYear(index).Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddYearMonth")
   err.Raise gErrhandler.LastErrNo, "UI_AddYearMonth", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveYearMonth(index As Long)
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblMonth(index))
      Call UI_RemoveControl(cboMonth(index))
      Call UI_RemoveControl(lblYear(index))
      Call UI_RemoveControl(txtYear(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveYearMonth")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveYearMonth", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddBudgetYear(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblBudgetYear, False, pCaption, , isRequire)
      Call UI_AddControl(txtBudgetYear, True)
      txtBudgetYear.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddBudgetYear")
   err.Raise gErrhandler.LastErrNo, "UI_AddBudgetYear", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveBudgetYear()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblBudgetYear)
      Call UI_RemoveControl(txtBudgetYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveBudgetYear")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveBudgetYear", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddPlanRepairEqStatus(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblPlanRepairEqStatus, False, pCaption, , isRequire)
      Call UI_AddControl(cboPlanRepairEqStatus, True)
      cboPlanRepairEqStatus.listindex = 4
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddPlanRepairEqStatus")
   err.Raise gErrhandler.LastErrNo, "UI_AddPlanRepairEqStatus", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemovePlanRepairEqStatus()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblPlanRepairEqStatus)
      Call UI_RemoveControl(cboPlanRepairEqStatus)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemovePlanRepairEqStatus")
   err.Raise gErrhandler.LastErrNo, "UI_RemovePlanRepairEqStatus", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddEQType(index As Integer, pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblEqType(index), False, pCaption, , isRequire)
      Call UI_AddControl(txtEqType(index), False)
      Call UI_AddControl(cmdEqType(index), False)
      Call UI_AddControl(txtEqTypeDesc(index), True)
      txtEqType(index).Text = ""
      txtEqTypeDesc(index).Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddEQType")
   err.Raise gErrhandler.LastErrNo, "UI_AddEQType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveEQType(index As Integer)
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblEqType(index))
      Call UI_RemoveControl(txtEqType(index))
      Call UI_RemoveControl(cmdEqType(index))
      Call UI_RemoveControl(txtEqTypeDesc(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveEQType")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveEQType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddMachine(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      
      MskMachine.tag = ""
      Call UI_AddControl(lblMskMachine, False, pCaption, , isRequire)
      Call UI_AddControl(MskMachine, False)
      Call UI_AddControl(cmdMachine, True)
      
      If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
         MskMachine.Text = gConstMachineFormat8
      Else
         MskMachine.Text = gConstMachineFormat9
      End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddMachine")
   err.Raise gErrhandler.LastErrNo, "UI_AddMachine", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveMachine()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblMskMachine)
      Call UI_RemoveControl(MskMachine)
      Call UI_RemoveControl(cmdMachine)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveMachine")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveMachine", gErrhandler.LastErrMsg
End Sub

Private Sub UI_RemoveMakeModel()
On Error GoTo ErrHandle
      txtEqModelCode.tag = ""
      Call UI_RemoveControl(lblEqModel)
      Call UI_RemoveControl(txtEqModelCode)
      Call UI_RemoveControl(cmdEqModel)
      Call UI_RemoveControl(txtEqModelName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveMakeModel")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveMakeModel", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddDate(index As Long, pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblMskDate(index), False, pCaption, , isRequire)
      Call UI_AddControl(mskDate(index), False)
      Call UI_AddControl(cmdDate(index), True)
      cmdDate(index).Picture = LoadResPicture("CALENDAR", 0)
      mskDate(index).Text = gConstMskDate
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddDate")
   err.Raise gErrhandler.LastErrNo, "UI_AddDate", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveDate(index As Long)
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblMskDate(index))
      Call UI_RemoveControl(mskDate(index))
      Call UI_RemoveControl(cmdDate(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveDate")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveDate", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddRepairType(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblRepairType, False, pCaption, , isRequire)
      Call UI_AddControl(cboRepairType, True)
      cboRepairType.listindex = -1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddRepairType")
   err.Raise gErrhandler.LastErrNo, "UI_AddRepairType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveRepairType()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblRepairType)
      Call UI_RemoveControl(cboRepairType)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveRepairType")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveRepairType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddMachineType()
On Error GoTo ErrHandle
      Call UI_AddControl(fraMachineType, True, , 200)
      optType1.value = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddMachineType")
   err.Raise gErrhandler.LastErrNo, "UI_AddMachineType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveMachineType()
On Error GoTo ErrHandle
      Call UI_RemoveControl(fraMachineType)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveMachineType")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveMachineType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddDeadLine(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblDeadline, False, pCaption, , isRequire)
      txtUnit.MaxLength = 2
      txtUnit.MaxValue = 50
      Call UI_AddControl(txtUnit, False)
      Call UI_AddControl(lblUnit, True)
      txtUnit.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddDeadLine")
   err.Raise gErrhandler.LastErrNo, "UI_AddDeadLine", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveDeadLine()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblDeadline)
      Call UI_RemoveControl(txtUnit)
      Call UI_RemoveControl(lblUnit)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveDeadLine")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveDeadLine", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddProgress(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblProgress, False, pCaption, , isRequire)
      Call UI_AddControl(txtProgress, False)
      Call UI_AddControl(cmdProgress, False)
      Call UI_AddControl(txtProgressDesc, True)
      txtProgress.Text = ""
      txtProgressDesc.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddProgress")
   err.Raise gErrhandler.LastErrNo, "UI_AddProgress", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveProgress()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblProgress)
      Call UI_RemoveControl(txtProgress)
      Call UI_RemoveControl(cmdProgress)
      Call UI_RemoveControl(txtProgressDesc)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveProgress")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveProgress", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddServicePrivateType(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblServicePrivateType, False, pCaption, , isRequire)
      Call UI_AddControl(cboServicePrivateType, True)
      cboServicePrivateType.listindex = -1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddServicePrivateType")
   err.Raise gErrhandler.LastErrNo, "UI_AddServicePrivateType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveServicePrivateType()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblServicePrivateType)
      Call UI_RemoveControl(cboServicePrivateType)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveServicePrivateType")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveServicePrivateType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddCompany(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblCompany, False, pCaption, , isRequire)
      Call UI_AddControl(txtCompany, True)
      txtCompany.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddCompany")
   err.Raise gErrhandler.LastErrNo, "UI_AddCompany", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveCompany()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblCompany)
      Call UI_RemoveControl(txtCompany)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveCompany")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveCompany", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddDocNo(pCaption As String, pDocType As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblDocNo, False, pCaption, , isRequire)
      Call UI_AddControl(txtDocNo, False)
      Call UI_AddControl(cmdDocNo, True)
      txtDocNo.Text = ""
      lblDocNo.tag = pDocType
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddDocNo")
   err.Raise gErrhandler.LastErrNo, "UI_AddDocNo", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveDocNo()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblDocNo)
      Call UI_RemoveControl(txtDocNo)
      Call UI_RemoveControl(cmdDocNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveDocNo")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveDocNo", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddFlagOwner(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      
      Call UI_AddControl(lblFlagOwner, False, pCaption, , isRequire)
      Call UI_AddControl(cboFlagOwner, True)
      cboFlagOwner.listindex = -1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddFlagOwner")
   err.Raise gErrhandler.LastErrNo, "UI_AddFlagOwner", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveFlagOwner()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblFlagOwner)
      Call UI_RemoveControl(cboFlagOwner)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveFlagOwner")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveFlagOwner", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddJComponent(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      
      Call UI_AddControl(lblComponent, False, pCaption, , isRequire)
      Call UI_AddControl(cboComponent, True)
      cboComponent.listindex = -1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddJobType")
   err.Raise gErrhandler.LastErrNo, "UI_AddJobType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddJobType(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      
      Call UI_AddControl(lblJobType, False, pCaption, , isRequire)
      Call UI_AddControl(cboJobType, True)
      cboJobType.listindex = -1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddJobType")
   err.Raise gErrhandler.LastErrNo, "UI_AddJobType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveJobType()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblJobType)
      Call UI_RemoveControl(cboJobType)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveJobType")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveJobType", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddPart(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblPart, False, pCaption, , isRequire)
      Call UI_AddControl(txtPart, False)
      Call UI_AddControl(cmdPart, False)
      Call UI_AddControl(txtPartName, True)
      txtPart.Text = ""
      mPartID = ""
      txtPartName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddPart")
   err.Raise gErrhandler.LastErrNo, "UI_AddPart", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemovePart()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblPart)
      Call UI_RemoveControl(txtPart)
      Call UI_RemoveControl(cmdPart)
      Call UI_RemoveControl(txtPartName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemovePart")
   err.Raise gErrhandler.LastErrNo, "UI_RemovePart", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddPartMake(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblPartMake, False, pCaption, , isRequire)
      Call UI_AddControl(txtPartMake, False)
      Call UI_AddControl(cmdPartMake, False)
      Call UI_AddControl(txtPartMakeName, True)
      txtPartMake.Text = ""
      mMakeID = ""
      txtPartMakeName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddPartMake")
   err.Raise gErrhandler.LastErrNo, "UI_AddPartMake", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemovePartMake()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblPartMake)
      Call UI_RemoveControl(txtPartMake)
      Call UI_RemoveControl(cmdPartMake)
      Call UI_RemoveControl(txtPartMakeName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemovePartMake")
   err.Raise gErrhandler.LastErrNo, "UI_RemovePartMake", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddMeter(index As Long, pCaption As String, Optional isRequire As Boolean = False, Optional isNewLine As Boolean = True)
On Error GoTo ErrHandle
      Call UI_AddControl(lblMeter(index), False, pCaption, , isRequire)
      Call UI_AddControl(txtMeter(index), isNewLine)
      txtMeter(index).Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddMeter")
   err.Raise gErrhandler.LastErrNo, "UI_AddMeter", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveMeter(index As Long)
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblMeter(index))
      Call UI_RemoveControl(txtMeter(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveMeter")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveMeter", gErrhandler.LastErrMsg
End Sub


Private Sub UI_AddEqMake(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblEqMake, False, pCaption, , isRequire)
      Call UI_AddControl(txtEqMake, False)
      Call UI_AddControl(cmdEqMake, False)
      Call UI_AddControl(txtEqMakeName, True)
      txtEqMake.Text = ""
      txtEqMakeName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddEqMake")
   err.Raise gErrhandler.LastErrNo, "UI_AddEqMake", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveEqMake()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblEqMake)
      Call UI_RemoveControl(txtEqMake)
      Call UI_RemoveControl(cmdEqMake)
      Call UI_RemoveControl(txtEqMakeName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveEqMake")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveEqMake", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddEqSystem(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(lblEqSystem, False, pCaption, , isRequire)
      Call UI_AddControl(txtEqSystemCode, False)
      Call UI_AddControl(cmdEqSystem, False)
      Call UI_AddControl(txtEqSystemName, True)
      txtEqSystemCode.Text = ""
      txtEqSystemName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddEqSystem")
   err.Raise gErrhandler.LastErrNo, "UI_AddEqSystem", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveEqSystem()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblEqSystem)
      Call UI_RemoveControl(txtEqSystemCode)
      Call UI_RemoveControl(cmdEqSystem)
      Call UI_RemoveControl(txtEqSystemName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveEqSystem")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveEqSystem", gErrhandler.LastErrMsg
End Sub

Private Sub UI_AddServiceType(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      
      Call UI_AddControl(lblServiceType, False, pCaption, , isRequire)
      Call UI_AddControl(cboServiceType, True)
      cboServiceType.listindex = -1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddServiceType")
   err.Raise gErrhandler.LastErrNo, "UI_AddServiceType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveServiceType()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblServiceType)
      Call UI_RemoveControl(cboServiceType)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveServiceType")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveServiceType", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddServiceCar(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
    
      Call UI_AddControl(lblServiceCar, False, pCaption, , isRequire)
      Call UI_AddControl(cboServiceCar, True)
      cboServiceCar.listindex = -1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddServiceCar")
   err.Raise gErrhandler.LastErrNo, "UI_AddServiceCar", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveServiceCar()
On Error GoTo ErrHandle
      Call UI_RemoveControl(lblServiceCar)
      Call UI_RemoveControl(cboServiceCar)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveServiceCar")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveServiceCar", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddFlagForTrans(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(chkFlagForTrans, True, pCaption, 1650, isRequire)
      chkFlagForTrans.value = CONST_CHECK_BOX_FALSE
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddFlagForTrans")
   err.Raise gErrhandler.LastErrNo, "UI_AddFlagForTrans", gErrhandler.LastErrMsg
End Sub
Private Sub UI_AddAllORG(pCaption As String, Optional isRequire As Boolean = False)
On Error GoTo ErrHandle
      Call UI_AddControl(chkAllOrg, True, pCaption, 1650, isRequire)
      chkAllOrg.value = CONST_CHECK_BOX_FALSE
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_AddAllORG")
   err.Raise gErrhandler.LastErrNo, "UI_AddAllORG", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveFlagForTrans()
On Error GoTo ErrHandle
      Call UI_RemoveControl(chkFlagForTrans)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveFlagForTrans")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveFlagForTrans", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveAllOrg()
   On Error GoTo ErrHandle
      Call UI_RemoveControl(chkAllOrg)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveAllOrg")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveAllOrg", gErrhandler.LastErrMsg
End Sub
Private Sub UI_RemoveCboComponent()
   On Error GoTo ErrHandle
   Call UI_RemoveControl(cboComponent)
   Call UI_RemoveControl(lblComponent)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UI_RemoveAllOrg")
   err.Raise gErrhandler.LastErrNo, "UI_RemoveAllOrg", gErrhandler.LastErrMsg
End Sub
