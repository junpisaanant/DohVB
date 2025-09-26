VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS360 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   1260
   ClientTop       =   1560
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   7290
      TabIndex        =   3
      Top             =   6660
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   6480
      Width           =   6255
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   1005
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   5730
         TabIndex        =   2
         Top             =   180
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1260
         TabIndex        =   6
         Top             =   180
         Width           =   4410
         _ExtentX        =   7779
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
      TabIndex        =   25
      Top             =   9750
      Width           =   5445
      Begin VB.ComboBox cboBudgetEquipType129 
         Height          =   315
         Left            =   1140
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Top             =   1110
         Width           =   1995
      End
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   1890
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   390
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   1890
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin EMS.SmartTextBox txtDescOrg129 
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   750
         Width           =   2685
         _ExtentX        =   4736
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
      Begin EMS.SmartTextBox txtDescOrg129 
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   390
         Width           =   2685
         _ExtentX        =   4736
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
      Begin MSMask.MaskEdBox mskOrgid129 
         Height          =   300
         Index           =   0
         Left            =   1170
         TabIndex        =   31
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
         Left            =   1170
         TabIndex        =   32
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
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   270
         TabIndex        =   35
         Top             =   1170
         Width           =   915
      End
      Begin VB.Label Label45 
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน "
         Height          =   195
         Left            =   330
         TabIndex        =   34
         Top             =   420
         Width           =   885
      End
      Begin VB.Label Label44 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   810
         TabIndex        =   33
         Top             =   780
         Width           =   285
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
      Left            =   3810
      TabIndex        =   18
      Top             =   9540
      Width           =   5445
      Begin VB.ComboBox cboBudgetEquipType128 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   900
         Width           =   1995
      End
      Begin EMS.SmartTextBox txtEqTypeCode20_From 
         Height          =   315
         Left            =   1920
         TabIndex        =   20
         Top             =   510
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtEqTypeCode20_To 
         Height          =   315
         Left            =   2970
         TabIndex        =   21
         Top             =   510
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
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label47 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1050
         TabIndex        =   24
         Top             =   960
         Width           =   915
      End
      Begin VB.Label Label821 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   690
         TabIndex        =   23
         Top             =   570
         Width           =   1215
      End
      Begin VB.Label Label43 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2760
         TabIndex        =   22
         Top             =   540
         Width           =   315
      End
   End
   Begin VB.CommandButton cmdEnd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10230
      TabIndex        =   5
      Top             =   6660
      Width           =   1450
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตัวอย่างก่อนพิมพ์"
      Height          =   375
      Left            =   8760
      TabIndex        =   4
      Top             =   6660
      Width           =   1450
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   11715
      Begin VB.Frame franame 
         BackColor       =   &H00FFFFFF&
         Height          =   735
         Left            =   5640
         TabIndex        =   16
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
            TabIndex        =   17
            Top             =   150
            Width           =   5595
         End
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เงื่อนไขการออกรายงาน"
         Height          =   5565
         Left            =   5640
         TabIndex        =   9
         Top             =   870
         Width           =   5955
         Begin VB.Frame frmACCR328 
            BackColor       =   &H0080C0FF&
            Caption         =   "R307,328"
            Height          =   1995
            Left            =   90
            TabIndex        =   61
            Top             =   1800
            Width           =   5805
            Begin EMS.SmartTextBox txtChequeNoTo 
               Height          =   315
               Left            =   4005
               TabIndex        =   298
               Top             =   1080
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxLength       =   8
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtChequeNoFr 
               Height          =   315
               Left            =   2030
               TabIndex        =   296
               Top             =   1080
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxLength       =   8
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   1
               Left            =   5175
               Style           =   1  'Graphical
               TabIndex        =   68
               Top             =   720
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   0
               Left            =   3200
               Style           =   1  'Graphical
               TabIndex        =   66
               Top             =   720
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgR328 
               Caption         =   "..."
               Height          =   315
               Left            =   2265
               TabIndex        =   64
               Top             =   360
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR328 
               Height          =   315
               Left            =   2670
               TabIndex        =   62
               TabStop         =   0   'False
               Top             =   360
               Width           =   2880
               _ExtentX        =   5080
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR328 
               Height          =   315
               Left            =   1530
               TabIndex        =   63
               Top             =   360
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   0
               Left            =   2040
               TabIndex        =   65
               Top             =   720
               Width           =   1140
               _ExtentX        =   2011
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
               Left            =   4020
               TabIndex        =   67
               Top             =   720
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               Height          =   195
               Left            =   3810
               TabIndex        =   297
               Top             =   1140
               Width           =   180
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่เช็ค"
               Height          =   195
               Left            =   1340
               TabIndex        =   295
               Top             =   1140
               Width           =   645
            End
            Begin VB.Label Label72 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3810
               TabIndex        =   175
               Top             =   780
               Width           =   180
            End
            Begin VB.Label Label71 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่จัดทำเช็ค"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1010
               TabIndex        =   174
               Top             =   780
               Width           =   975
            End
            Begin VB.Label lblOrgR328 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   765
               TabIndex        =   173
               Top             =   420
               Width           =   690
            End
         End
         Begin VB.Frame frmACCR307 
            BackColor       =   &H00FFC0C0&
            Caption         =   "R314,20,29"
            Height          =   915
            Left            =   4380
            TabIndex        =   206
            Top             =   1170
            Width           =   1095
            Begin VB.ComboBox cboSrhType 
               Height          =   315
               Left            =   3690
               TabIndex        =   301
               Text            =   "cboSrhType"
               Top             =   690
               Width           =   1665
            End
            Begin VB.CommandButton Command8 
               Caption         =   "..."
               Height          =   315
               Left            =   2160
               TabIndex        =   102
               Top             =   315
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   9
               Left            =   2580
               Style           =   1  'Graphical
               TabIndex        =   104
               Top             =   690
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR307 
               Height          =   315
               Left            =   2565
               TabIndex        =   105
               TabStop         =   0   'False
               Top             =   315
               Width           =   2880
               _ExtentX        =   5080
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR307 
               Height          =   315
               Left            =   1410
               TabIndex        =   101
               Top             =   315
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   9
               Left            =   1410
               TabIndex        =   103
               Top             =   690
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblR329 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภท"
               Height          =   195
               Left            =   3060
               TabIndex        =   302
               Top             =   750
               Width           =   555
            End
            Begin VB.Label Label97 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   675
               TabIndex        =   208
               Top             =   375
               Width           =   690
            End
            Begin VB.Label Label95 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่เช็ค"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   735
               TabIndex        =   207
               Top             =   750
               Width           =   600
            End
         End
         Begin VB.Frame frmACCR310 
            BackColor       =   &H00C0E0FF&
            Caption         =   "R310"
            Height          =   795
            Left            =   1170
            TabIndex        =   221
            Top             =   300
            Width           =   1005
            Begin VB.CommandButton Command11 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   126
               Top             =   315
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   15
               Left            =   4480
               Style           =   1  'Graphical
               TabIndex        =   132
               Top             =   1030
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   14
               Left            =   2460
               Style           =   1  'Graphical
               TabIndex        =   130
               Top             =   1030
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR310 
               Height          =   315
               Left            =   2445
               TabIndex        =   127
               TabStop         =   0   'False
               Top             =   315
               Width           =   2880
               _ExtentX        =   5080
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR310 
               Height          =   315
               Left            =   1290
               TabIndex        =   125
               Top             =   315
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   14
               Left            =   1290
               TabIndex        =   129
               Top             =   1030
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   15
               Left            =   3330
               TabIndex        =   131
               Top             =   1035
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr310 
               Height          =   315
               Left            =   1290
               TabIndex        =   128
               Top             =   680
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label lblBgYear310 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   375
               TabIndex        =   279
               Top             =   740
               Width           =   870
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   555
               TabIndex        =   224
               Top             =   375
               Width           =   690
            End
            Begin VB.Label labDateR310 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   930
               TabIndex        =   223
               Top             =   1090
               Width           =   315
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3020
               TabIndex        =   222
               Top             =   1095
               Width           =   180
            End
         End
         Begin VB.Frame frmACCR302 
            BackColor       =   &H00FFFFC0&
            Caption         =   "R302,15,26"
            Height          =   795
            Left            =   2250
            TabIndex        =   176
            Top             =   300
            Width           =   1080
            Begin VB.ComboBox cboMonthAccr302 
               Height          =   315
               Left            =   3045
               Style           =   2  'Dropdown List
               TabIndex        =   72
               Top             =   690
               Width           =   1485
            End
            Begin VB.CommandButton cmdOrgR302 
               Caption         =   "..."
               Height          =   315
               Left            =   2055
               TabIndex        =   70
               Top             =   315
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR302 
               Height          =   315
               Left            =   2490
               TabIndex        =   177
               TabStop         =   0   'False
               Top             =   315
               Width           =   2760
               _ExtentX        =   4868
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR302 
               Height          =   315
               Left            =   1290
               TabIndex        =   69
               Top             =   315
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox cboYearAccr302 
               Height          =   315
               Left            =   1290
               TabIndex        =   71
               Top             =   690
               Width           =   720
               _ExtentX        =   1270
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
            Begin VB.Label Label74 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   2565
               TabIndex        =   180
               Top             =   750
               Width           =   390
            End
            Begin VB.Label Label73 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปี"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1110
               TabIndex        =   179
               Top             =   750
               Width           =   105
            End
            Begin VB.Label Label75 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   525
               TabIndex        =   178
               Top             =   360
               Width           =   690
            End
         End
         Begin VB.Frame frmACCR318 
            BackColor       =   &H00C0FFC0&
            Caption         =   "R318"
            Height          =   915
            Left            =   3330
            TabIndex        =   240
            Top             =   2880
            Width           =   1005
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   27
               Left            =   4350
               Style           =   1  'Graphical
               TabIndex        =   287
               Top             =   1045
               Width           =   375
            End
            Begin VB.CommandButton Command19 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   168
               Top             =   300
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   25
               Left            =   2460
               Style           =   1  'Graphical
               TabIndex        =   172
               Top             =   1045
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR318 
               Height          =   315
               Left            =   2445
               TabIndex        =   169
               TabStop         =   0   'False
               Top             =   300
               Width           =   3000
               _ExtentX        =   5292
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR318 
               Height          =   315
               Left            =   1290
               TabIndex        =   167
               Top             =   300
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   25
               Left            =   1290
               TabIndex        =   171
               Top             =   1045
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr318 
               Height          =   315
               Left            =   1290
               TabIndex        =   170
               Top             =   670
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   27
               Left            =   3180
               TabIndex        =   288
               Top             =   1045
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   2
               Left            =   2910
               TabIndex        =   289
               Top             =   1105
               Width           =   180
            End
            Begin VB.Label Label28 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   345
               TabIndex        =   263
               Top             =   730
               Width           =   870
            End
            Begin VB.Label Label26 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   525
               TabIndex        =   242
               Top             =   360
               Width           =   690
            End
            Begin VB.Label Label25 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่รับเงิน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   0
               Left            =   435
               TabIndex        =   241
               Top             =   1105
               Width           =   780
            End
         End
         Begin VB.Frame frmACCR317 
            BackColor       =   &H00FFFFC0&
            Caption         =   "R317"
            Height          =   915
            Left            =   2250
            TabIndex        =   259
            Top             =   2880
            Width           =   1005
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   26
               Left            =   4430
               Style           =   1  'Graphical
               TabIndex        =   284
               Top             =   1020
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   24
               Left            =   2460
               Style           =   1  'Graphical
               TabIndex        =   166
               Top             =   1020
               Width           =   375
            End
            Begin VB.CommandButton Command18 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   162
               Top             =   300
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR317 
               Height          =   315
               Left            =   2445
               TabIndex        =   163
               TabStop         =   0   'False
               Top             =   300
               Width           =   2880
               _ExtentX        =   5080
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR317 
               Height          =   315
               Left            =   1290
               TabIndex        =   161
               Top             =   300
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   24
               Left            =   1290
               TabIndex        =   165
               Top             =   1020
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr317 
               Height          =   315
               Left            =   1290
               TabIndex        =   164
               Top             =   660
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   26
               Left            =   3255
               TabIndex        =   285
               Top             =   1020
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   2960
               TabIndex        =   286
               Top             =   1080
               Width           =   180
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   300
               TabIndex        =   262
               Top             =   720
               Width           =   870
            End
            Begin VB.Label Label24 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่จ่ายเงิน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   345
               TabIndex        =   261
               Top             =   1080
               Width           =   855
            End
            Begin VB.Label Label23 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   525
               TabIndex        =   260
               Top             =   360
               Width           =   690
            End
         End
         Begin VB.Frame frmACCR316 
            BackColor       =   &H00FFC0C0&
            Caption         =   "R316"
            Height          =   795
            Left            =   4380
            TabIndex        =   236
            Top             =   2010
            Width           =   1035
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   17
               Left            =   4380
               Style           =   1  'Graphical
               TabIndex        =   159
               Top             =   1030
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   23
               Left            =   2460
               Style           =   1  'Graphical
               TabIndex        =   157
               Top             =   1030
               Width           =   375
            End
            Begin VB.CommandButton Command17 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   153
               Top             =   315
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR316 
               Height          =   315
               Left            =   2445
               TabIndex        =   154
               TabStop         =   0   'False
               Top             =   315
               Width           =   3000
               _ExtentX        =   5292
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR316 
               Height          =   315
               Left            =   1290
               TabIndex        =   152
               Top             =   315
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   23
               Left            =   1290
               TabIndex        =   156
               Top             =   1030
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtNoreqAccr316 
               Height          =   315
               Left            =   1290
               TabIndex        =   160
               Top             =   1400
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtYearAccr316 
               Height          =   315
               Left            =   1290
               TabIndex        =   155
               Top             =   680
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   17
               Left            =   3210
               TabIndex        =   158
               Top             =   1030
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.ComboBox cboBankType 
               Height          =   315
               Index           =   1
               Left            =   1290
               Style           =   2  'Dropdown List
               TabIndex        =   308
               Top             =   1755
               Width           =   3555
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   2960
               TabIndex        =   283
               Top             =   1090
               Width           =   180
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   345
               TabIndex        =   258
               Top             =   740
               Width           =   870
            End
            Begin VB.Label Label22 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่นำฝาก"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   420
               TabIndex        =   239
               Top             =   1090
               Width           =   795
            End
            Begin VB.Label Label21 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   525
               TabIndex        =   238
               Top             =   375
               Width           =   690
            End
            Begin VB.Label Label20 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ใบนำฝาก"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   180
               TabIndex        =   237
               Top             =   1460
               Width           =   1035
            End
            Begin VB.Label lblBankType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทบัญชี"
               Height          =   195
               Index           =   1
               Left            =   90
               TabIndex        =   307
               Top             =   1815
               Width           =   1125
            End
         End
         Begin VB.Frame frmACCR322 
            BackColor       =   &H00FFFFC0&
            Caption         =   "R322"
            Height          =   795
            Left            =   2250
            TabIndex        =   246
            Top             =   2040
            Width           =   1005
            Begin VB.CommandButton Command26 
               Caption         =   "..."
               Height          =   315
               Left            =   4740
               TabIndex        =   253
               TabStop         =   0   'False
               Top             =   690
               Width           =   375
            End
            Begin VB.CommandButton Command23 
               Caption         =   "..."
               Height          =   315
               Left            =   2265
               TabIndex        =   247
               TabStop         =   0   'False
               Top             =   300
               Width           =   375
            End
            Begin EMS.SmartTextBox SmartTextBox37 
               Height          =   315
               Left            =   2685
               TabIndex        =   248
               Top             =   300
               Width           =   2430
               _ExtentX        =   4286
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox MaskEdBox22 
               Height          =   315
               Left            =   1500
               TabIndex        =   249
               Top             =   300
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox SmartTextBox38 
               Height          =   315
               Left            =   1500
               TabIndex        =   250
               Top             =   690
               Width           =   3195
               _ExtentX        =   5636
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
            Begin VB.Label Label42 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   390
               TabIndex        =   252
               Top             =   360
               Width           =   1065
            End
            Begin VB.Label Label37 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ลูกจ้าง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   270
               TabIndex        =   251
               Top             =   750
               Width           =   1185
            End
         End
         Begin VB.Frame frmACCF301 
            BackColor       =   &H00C0E0FF&
            Caption         =   "F301"
            Height          =   795
            Left            =   1170
            TabIndex        =   15
            Top             =   2070
            Width           =   1005
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   56
               Top             =   300
               Width           =   375
            End
            Begin EMS.SmartTextBox txtReqNoF301 
               Height          =   315
               Left            =   1290
               TabIndex        =   57
               Top             =   690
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
            Begin EMS.SmartTextBox txtReqNo_To 
               Height          =   315
               Left            =   3255
               TabIndex        =   58
               Top             =   690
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
            Begin EMS.SmartTextBox txtOrgNameF301 
               Height          =   315
               Left            =   2460
               TabIndex        =   54
               TabStop         =   0   'False
               Top             =   300
               Width           =   2880
               _ExtentX        =   5080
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgF301 
               Height          =   315
               Left            =   1290
               TabIndex        =   55
               Top             =   300
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label61 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   495
               TabIndex        =   59
               Top             =   360
               Width           =   690
            End
            Begin VB.Label Label67 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2985
               TabIndex        =   53
               Top             =   750
               Width           =   180
            End
            Begin VB.Label Label66 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ฎีกา"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   540
               TabIndex        =   52
               Top             =   750
               Width           =   645
            End
         End
         Begin VB.Frame ACCR102 
            BackColor       =   &H00C0C0FF&
            Caption         =   "R102"
            Height          =   795
            Left            =   90
            TabIndex        =   10
            Top             =   2070
            Width           =   1005
            Begin VB.ComboBox Combo4 
               Height          =   315
               Left            =   4020
               TabIndex        =   12
               Text            =   "1"
               Top             =   240
               Width           =   1215
            End
            Begin VB.ComboBox Combo5 
               Height          =   315
               Left            =   1305
               TabIndex        =   11
               Text            =   "2553"
               Top             =   240
               Width           =   1215
            End
            Begin VB.Label Label68 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "งวดที่"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3000
               TabIndex        =   14
               Top             =   285
               Width           =   975
            End
            Begin VB.Label Label69 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00000000&
               Height          =   255
               Index           =   0
               Left            =   225
               TabIndex        =   13
               Top             =   285
               Width           =   975
            End
         End
         Begin VB.Frame frmACCR305 
            BackColor       =   &H00C0FFC0&
            Caption         =   "R305"
            Height          =   795
            Left            =   3330
            TabIndex        =   192
            Top             =   1170
            Width           =   1005
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   5
               Left            =   4470
               Style           =   1  'Graphical
               TabIndex        =   87
               Top             =   680
               Width           =   375
            End
            Begin VB.CommandButton Command6 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   83
               Top             =   315
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   4
               Left            =   2460
               Style           =   1  'Graphical
               TabIndex        =   85
               Top             =   680
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR305 
               Height          =   315
               Left            =   2445
               TabIndex        =   193
               TabStop         =   0   'False
               Top             =   315
               Width           =   3000
               _ExtentX        =   5292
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR305 
               Height          =   315
               Left            =   1290
               TabIndex        =   82
               Top             =   315
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   4
               Left            =   1290
               TabIndex        =   84
               Top             =   680
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtReqnoAccr305 
               Height          =   315
               Left            =   1290
               TabIndex        =   88
               Top             =   1040
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
               Height          =   315
               Index           =   5
               Left            =   3300
               TabIndex        =   86
               Top             =   675
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label84 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2980
               TabIndex        =   197
               Top             =   735
               Width           =   180
            End
            Begin VB.Label Label88 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ฎีกา"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   540
               TabIndex        =   196
               Top             =   1100
               Width           =   645
            End
            Begin VB.Label Label87 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   495
               TabIndex        =   195
               Top             =   375
               Width           =   690
            End
            Begin VB.Label Label86 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่รับเอกสาร"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   150
               TabIndex        =   194
               Top             =   740
               Width           =   1035
            End
         End
         Begin VB.Frame frmACCR319 
            BackColor       =   &H00C0E0FF&
            Caption         =   "R319"
            Height          =   795
            Left            =   1170
            TabIndex        =   243
            Top             =   1170
            Width           =   1005
            Begin MSMask.MaskEdBox txtCardIdAccr320 
               Height          =   315
               Left            =   1800
               TabIndex        =   273
               Top             =   1280
               Width           =   1725
               _ExtentX        =   3043
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   17
               Mask            =   "#-####-#####-##-#"
               PromptChar      =   "_"
            End
            Begin VB.CommandButton Command21 
               Caption         =   "..."
               Height          =   315
               Left            =   2540
               TabIndex        =   269
               Top             =   540
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR320 
               Height          =   315
               Left            =   2940
               TabIndex        =   271
               TabStop         =   0   'False
               Top             =   540
               Width           =   2550
               _ExtentX        =   4498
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR320 
               Height          =   315
               Left            =   1800
               TabIndex        =   268
               Top             =   540
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboBorrowName 
               Height          =   315
               Left            =   1800
               TabIndex        =   272
               Top             =   900
               Width           =   3675
               _ExtentX        =   6482
               _ExtentY        =   556
               LockLevel       =   1
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               RoleName        =   "ผู้ยืม"
            End
            Begin EMS.SmartTextBox txtYearAccr320 
               Height          =   315
               Left            =   1800
               TabIndex        =   266
               Top             =   180
               Width           =   720
               _ExtentX        =   1270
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
            Begin MSMask.MaskEdBox mskDocNoAccr320 
               Height          =   315
               Left            =   1800
               TabIndex        =   274
               Top             =   1640
               Width           =   1725
               _ExtentX        =   3043
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   15
               Mask            =   "บย.###/####/###"
               PromptChar      =   "_"
            End
            Begin VB.Label Label31 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขประจำตัวประชาชน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   195
               TabIndex        =   265
               Top             =   1340
               Width           =   1560
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   885
               TabIndex        =   254
               Top             =   240
               Width           =   870
            End
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อผู้ยืม"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1245
               TabIndex        =   60
               Top             =   960
               Width           =   510
            End
            Begin VB.Label Label36 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1065
               TabIndex        =   245
               Top             =   600
               Width           =   690
            End
            Begin VB.Label Label35 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่สัญญาการยืมเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   210
               TabIndex        =   244
               Top             =   1700
               Width           =   1545
            End
         End
         Begin VB.Frame frmACCR308 
            BackColor       =   &H00C0C0FF&
            Caption         =   "R308"
            Height          =   795
            Left            =   90
            TabIndex        =   209
            Top             =   1170
            Width           =   1005
            Begin VB.ComboBox cboRequestType 
               Height          =   315
               Left            =   1290
               Style           =   2  'Dropdown List
               TabIndex        =   281
               Top             =   1400
               Width           =   1665
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   10
               Left            =   4630
               Style           =   1  'Graphical
               TabIndex        =   111
               Top             =   680
               Width           =   375
            End
            Begin VB.CommandButton Command9 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   107
               Top             =   315
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   11
               Left            =   2460
               Style           =   1  'Graphical
               TabIndex        =   109
               Top             =   680
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR308 
               Height          =   315
               Left            =   2445
               TabIndex        =   123
               TabStop         =   0   'False
               Top             =   315
               Width           =   2880
               _ExtentX        =   5080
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR308 
               Height          =   315
               Left            =   1290
               TabIndex        =   106
               Top             =   315
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   11
               Left            =   1290
               TabIndex        =   108
               Top             =   680
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtReqnofromAccr308 
               Height          =   315
               Left            =   1290
               TabIndex        =   112
               Top             =   1040
               Width           =   1665
               _ExtentX        =   2937
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               MaxLength       =   10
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   10
               Left            =   3450
               TabIndex        =   110
               Top             =   680
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtReqnotoAccr308 
               Height          =   315
               Left            =   3450
               TabIndex        =   113
               Top             =   1040
               Width           =   1815
               _ExtentX        =   3201
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               MaxLength       =   10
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
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภท"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   660
               TabIndex        =   280
               Top             =   1460
               Width           =   555
            End
            Begin VB.Label Label101 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3135
               TabIndex        =   214
               Top             =   740
               Width           =   180
            End
            Begin VB.Label Label100 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ฎีกา"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   570
               TabIndex        =   213
               Top             =   1100
               Width           =   645
            End
            Begin VB.Label Label99 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   525
               TabIndex        =   212
               Top             =   375
               Width           =   690
            End
            Begin VB.Label Label98 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่จ่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   630
               TabIndex        =   211
               Top             =   740
               Width           =   585
            End
            Begin VB.Label Label94 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3135
               TabIndex        =   210
               Top             =   1100
               Width           =   180
            End
         End
         Begin VB.Frame frmACCR311 
            BackColor       =   &H00FFC0C0&
            Caption         =   "R323"
            Height          =   795
            Left            =   4380
            TabIndex        =   225
            Top             =   330
            Width           =   915
            Begin EMS.SmartTextBox txtOfficerPos 
               Height          =   315
               Left            =   1290
               TabIndex        =   278
               Top             =   1470
               Width           =   3675
               _ExtentX        =   6482
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.ComboSelect cboOfficerName 
               Height          =   315
               Left            =   1290
               TabIndex        =   276
               Top             =   1080
               Width           =   3675
               _ExtentX        =   6482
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
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   16
               Left            =   2475
               Style           =   1  'Graphical
               TabIndex        =   136
               Top             =   690
               Width           =   375
            End
            Begin VB.CommandButton Command12 
               Caption         =   "..."
               Height          =   315
               Left            =   2025
               TabIndex        =   134
               Top             =   315
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR311 
               Height          =   315
               Left            =   2415
               TabIndex        =   145
               TabStop         =   0   'False
               Top             =   315
               Width           =   3090
               _ExtentX        =   5450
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR311 
               Height          =   315
               Left            =   1290
               TabIndex        =   133
               Top             =   315
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   16
               Left            =   1290
               TabIndex        =   135
               Top             =   690
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label33 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   615
               TabIndex        =   277
               Top             =   1530
               Width           =   600
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อผู้รับผิดชอบ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   210
               TabIndex        =   275
               Top             =   1140
               Width           =   1005
            End
            Begin VB.Label Label30 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   900
               TabIndex        =   227
               Top             =   750
               Width           =   315
            End
            Begin VB.Label Label29 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   525
               TabIndex        =   226
               Top             =   375
               Width           =   690
            End
         End
         Begin VB.Frame frmACCR309 
            BackColor       =   &H00C0FFC0&
            Caption         =   "R309"
            Height          =   795
            Left            =   3330
            TabIndex        =   215
            Top             =   300
            Width           =   1005
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   13
               Left            =   4650
               Style           =   1  'Graphical
               TabIndex        =   122
               Top             =   1500
               Width           =   375
            End
            Begin VB.CommandButton Command10 
               Caption         =   "..."
               Height          =   315
               Left            =   2055
               TabIndex        =   115
               Top             =   345
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   12
               Left            =   2490
               Style           =   1  'Graphical
               TabIndex        =   120
               Top             =   1500
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR309 
               Height          =   315
               Left            =   2490
               TabIndex        =   124
               TabStop         =   0   'False
               Top             =   345
               Width           =   2760
               _ExtentX        =   4868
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR309 
               Height          =   315
               Left            =   1290
               TabIndex        =   114
               Top             =   345
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   12
               Left            =   1290
               TabIndex        =   119
               Top             =   1500
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtChNoFromAccr309 
               Height          =   315
               Left            =   1290
               TabIndex        =   117
               Top             =   1110
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               MaxLength       =   8
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               Height          =   315
               Index           =   13
               Left            =   3450
               TabIndex        =   121
               Top             =   1500
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtChNoToAccr309 
               Height          =   315
               Left            =   3450
               TabIndex        =   118
               Top             =   1110
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               MaxLength       =   8
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtYearAccr309 
               Height          =   315
               Left            =   1290
               TabIndex        =   116
               Top             =   720
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.ComboBox cboBankType 
               Height          =   315
               Index           =   0
               Left            =   1290
               Style           =   2  'Dropdown List
               TabIndex        =   310
               Top             =   1875
               Width           =   3735
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   0
               Left            =   345
               TabIndex        =   256
               Top             =   780
               Width           =   870
            End
            Begin VB.Label Label105 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3165
               TabIndex        =   220
               Top             =   1170
               Width           =   180
            End
            Begin VB.Label Label104 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สั่งจ่ายเช็ค"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   180
               TabIndex        =   219
               Top             =   1560
               Width           =   1035
            End
            Begin VB.Label Label103 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   525
               TabIndex        =   218
               Top             =   405
               Width           =   690
            End
            Begin VB.Label Label102 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่เช็ค"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   570
               TabIndex        =   217
               Top             =   1170
               Width           =   645
            End
            Begin VB.Label Label96 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3180
               TabIndex        =   216
               Top             =   1560
               Width           =   180
            End
            Begin VB.Label lblBankType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทบัญชี"
               Height          =   195
               Index           =   0
               Left            =   90
               TabIndex        =   309
               Top             =   1935
               Width           =   1125
            End
         End
         Begin VB.Frame frmACCR313 
            BackColor       =   &H00C0C0FF&
            Caption         =   "R313"
            Height          =   795
            Left            =   90
            TabIndex        =   232
            Top             =   300
            Width           =   1005
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   21
               Left            =   5070
               Style           =   1  'Graphical
               TabIndex        =   142
               Top             =   690
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   20
               Left            =   3060
               Style           =   1  'Graphical
               TabIndex        =   140
               Top             =   690
               Width           =   375
            End
            Begin VB.CommandButton Command14 
               Caption         =   "..."
               Height          =   315
               Left            =   2640
               TabIndex        =   138
               Top             =   315
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR313 
               Height          =   315
               Left            =   3040
               TabIndex        =   151
               TabStop         =   0   'False
               Top             =   315
               Width           =   2380
               _ExtentX        =   4207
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR313 
               Height          =   315
               Left            =   1890
               TabIndex        =   137
               Top             =   315
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   20
               Left            =   1890
               TabIndex        =   139
               Top             =   690
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   21
               Left            =   3900
               TabIndex        =   141
               Top             =   690
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr313 
               Height          =   315
               Left            =   1890
               TabIndex        =   267
               Top             =   1050
               Width           =   720
               _ExtentX        =   1270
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
            Begin VB.Label Label694 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   960
               TabIndex        =   257
               Top             =   1110
               Width           =   870
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3600
               TabIndex        =   235
               Top             =   750
               Width           =   180
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่รับเงินยืมทดรองจ่าย"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   105
               TabIndex        =   234
               Top             =   750
               Width           =   1725
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1140
               TabIndex        =   233
               Top             =   375
               Width           =   690
            End
         End
         Begin VB.Frame frmACCR303 
            BackColor       =   &H00C0FFC0&
            Caption         =   "R303"
            Height          =   795
            Left            =   3330
            TabIndex        =   181
            Top             =   2040
            Width           =   1005
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   29
               Left            =   4350
               Style           =   1  'Graphical
               TabIndex        =   292
               Top             =   690
               Width           =   345
            End
            Begin VB.ComboBox cboBookBankR303 
               Height          =   315
               Left            =   1110
               Style           =   2  'Dropdown List
               TabIndex        =   77
               Top             =   1080
               Width           =   4635
            End
            Begin VB.CommandButton Command4 
               Caption         =   "..."
               Height          =   315
               Left            =   1860
               TabIndex        =   74
               Top             =   300
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   2
               Left            =   2280
               Style           =   1  'Graphical
               TabIndex        =   76
               Top             =   690
               Width           =   345
            End
            Begin EMS.SmartTextBox txtOrgNameR303 
               Height          =   315
               Left            =   2280
               TabIndex        =   182
               TabStop         =   0   'False
               Top             =   300
               Width           =   3360
               _ExtentX        =   5927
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR303 
               Height          =   315
               Left            =   1110
               TabIndex        =   73
               Top             =   300
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   2
               Left            =   1110
               TabIndex        =   75
               Top             =   690
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   29
               Left            =   3180
               TabIndex        =   291
               Top             =   690
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label38 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               Height          =   195
               Left            =   2900
               TabIndex        =   290
               Top             =   750
               Width           =   180
            End
            Begin VB.Label Label76 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บัญชีธนาคาร"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   165
               TabIndex        =   185
               Top             =   1140
               Width           =   900
            End
            Begin VB.Label Label78 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   375
               TabIndex        =   184
               Top             =   360
               Width           =   690
            End
            Begin VB.Label Label77 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สั่งจ่ายเช็ค"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   30
               TabIndex        =   183
               Top             =   750
               Width           =   1035
            End
         End
         Begin VB.Frame frmACCR304 
            BackColor       =   &H00C0C0FF&
            Caption         =   "R304"
            Height          =   915
            Left            =   90
            TabIndex        =   186
            Top             =   2880
            Width           =   1005
            Begin VB.ComboBox cboBookBankR304 
               Height          =   315
               Left            =   990
               Style           =   2  'Dropdown List
               TabIndex        =   81
               Top             =   1050
               Width           =   4785
            End
            Begin VB.ComboBox cboMonthAccr304 
               Height          =   315
               Left            =   990
               Style           =   2  'Dropdown List
               TabIndex        =   80
               Top             =   680
               Width           =   1485
            End
            Begin VB.CommandButton Command5 
               Caption         =   "..."
               Height          =   315
               Left            =   1740
               TabIndex        =   79
               Top             =   300
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR304 
               Height          =   315
               Left            =   2145
               TabIndex        =   187
               TabStop         =   0   'False
               Top             =   300
               Width           =   3600
               _ExtentX        =   6350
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR304 
               Height          =   315
               Left            =   990
               TabIndex        =   78
               Top             =   300
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr304 
               Height          =   315
               Left            =   3000
               TabIndex        =   270
               Top             =   675
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label Label83 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   555
               TabIndex        =   191
               Top             =   740
               Width           =   390
            End
            Begin VB.Label Label82 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปี"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   2780
               TabIndex        =   190
               Top             =   735
               Width           =   105
            End
            Begin VB.Label Label80 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   255
               TabIndex        =   189
               Top             =   360
               Width           =   690
            End
            Begin VB.Label Label79 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บัญชีธนาคาร"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   45
               TabIndex        =   188
               Top             =   1110
               Width           =   900
            End
         End
         Begin VB.Frame frmACCR306 
            BackColor       =   &H00FFFFC0&
            Caption         =   "R306"
            Height          =   795
            Left            =   2250
            TabIndex        =   198
            Top             =   1170
            Width           =   1005
            Begin VB.CommandButton cmdOrg306 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   2040
               TabIndex        =   303
               Top             =   680
               Width           =   375
            End
            Begin VB.ComboBox cboReqType 
               Height          =   315
               Left            =   3690
               TabIndex        =   299
               Text            =   "cboReqType"
               Top             =   2220
               Width           =   1560
            End
            Begin VB.ComboBox cboStatus306 
               Height          =   315
               Left            =   1290
               TabIndex        =   294
               Text            =   "cboStatus306"
               Top             =   2220
               Width           =   1560
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   3
               Left            =   4860
               Style           =   1  'Graphical
               TabIndex        =   100
               Top             =   1860
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   8
               Left            =   2445
               Style           =   1  'Graphical
               TabIndex        =   98
               Top             =   1860
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   7
               Left            =   4860
               Style           =   1  'Graphical
               TabIndex        =   94
               Top             =   1080
               Width           =   375
            End
            Begin VB.CommandButton cmdOrg306 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   2040
               TabIndex        =   90
               Top             =   300
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   6
               Left            =   2460
               Style           =   1  'Graphical
               TabIndex        =   92
               Top             =   1080
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR306 
               Height          =   315
               Index           =   0
               Left            =   2445
               TabIndex        =   199
               TabStop         =   0   'False
               Top             =   300
               Width           =   2790
               _ExtentX        =   4921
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR306 
               Height          =   315
               Index           =   0
               Left            =   1290
               TabIndex        =   89
               Top             =   300
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   6
               Left            =   1290
               TabIndex        =   91
               Top             =   1080
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtReqnofromAccr306 
               Height          =   315
               Left            =   1290
               TabIndex        =   95
               Top             =   1470
               Width           =   1560
               _ExtentX        =   2752
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
               Height          =   315
               Index           =   7
               Left            =   3690
               TabIndex        =   93
               Top             =   1080
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   8
               Left            =   1290
               TabIndex        =   97
               Top             =   1860
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtReqnotoAccr306 
               Height          =   315
               Left            =   3690
               TabIndex        =   96
               Top             =   1470
               Width           =   1560
               _ExtentX        =   2752
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
               Height          =   315
               Index           =   3
               Left            =   3690
               TabIndex        =   99
               Top             =   1860
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtOrgNameR306 
               Height          =   315
               Index           =   1
               Left            =   2445
               TabIndex        =   304
               TabStop         =   0   'False
               Top             =   680
               Width           =   2790
               _ExtentX        =   4921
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR306 
               Height          =   315
               Index           =   1
               Left            =   1290
               TabIndex        =   305
               Top             =   680
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   270
               TabIndex        =   306
               Top             =   735
               Width           =   945
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภท"
               Height          =   195
               Left            =   2880
               TabIndex        =   300
               Top             =   2280
               Width           =   765
            End
            Begin VB.Label Label39 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "สถานะ"
               Height          =   195
               Left            =   510
               TabIndex        =   293
               Top             =   2280
               Width           =   705
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               Height          =   195
               Left            =   3150
               TabIndex        =   264
               Top             =   1860
               Width           =   495
            End
            Begin VB.Label Label93 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2550
               TabIndex        =   205
               Top             =   1470
               Width           =   1095
            End
            Begin VB.Label Label92 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ใบสำคัญ"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   135
               TabIndex        =   204
               Top             =   1890
               Width           =   1080
            End
            Begin VB.Label Label91 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ขอเบิก"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   135
               TabIndex        =   203
               Top             =   1110
               Width           =   1080
            End
            Begin VB.Label Label90 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   270
               TabIndex        =   202
               Top             =   360
               Width           =   945
            End
            Begin VB.Label Label89 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ฎีกา"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   201
               Top             =   1500
               Width           =   1095
            End
            Begin VB.Label Label85 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2565
               TabIndex        =   200
               Top             =   1110
               Width           =   1080
            End
         End
         Begin VB.Frame frmACCR312 
            BackColor       =   &H00FFC0C0&
            Caption         =   "R301,12,21,11,22"
            Height          =   825
            Left            =   4410
            TabIndex        =   228
            Top             =   2880
            Width           =   1455
            Begin VB.CommandButton Command13 
               Caption         =   "..."
               Height          =   315
               Left            =   2205
               TabIndex        =   144
               Top             =   330
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   19
               Left            =   5040
               Style           =   1  'Graphical
               TabIndex        =   150
               Top             =   720
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   18
               Left            =   2640
               Style           =   1  'Graphical
               TabIndex        =   148
               Top             =   720
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR312 
               Height          =   315
               Left            =   2595
               TabIndex        =   146
               TabStop         =   0   'False
               Top             =   330
               Width           =   2820
               _ExtentX        =   4974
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR312 
               Height          =   315
               Left            =   1470
               TabIndex        =   143
               Top             =   330
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   18
               Left            =   1470
               TabIndex        =   147
               Top             =   720
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   19
               Left            =   3870
               TabIndex        =   149
               Top             =   720
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label34 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   300
               TabIndex        =   231
               Top             =   390
               Width           =   1065
            End
            Begin VB.Label labDateCondition 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่บันทึกรายการ"
               ForeColor       =   &H00FF0000&
               Height          =   330
               Left            =   30
               TabIndex        =   230
               Top             =   750
               Width           =   1350
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3360
               TabIndex        =   229
               Top             =   780
               Width           =   420
            End
         End
         Begin EMS.uRptACCR327 usrRptACCR327 
            Height          =   795
            Left            =   90
            TabIndex        =   282
            Top             =   3780
            Width           =   1395
            _ExtentX        =   1931
            _ExtentY        =   1402
         End
      End
      Begin MSComctlLib.TreeView treeReport 
         Height          =   6135
         Left            =   120
         TabIndex        =   7
         Top             =   300
         Width           =   5415
         _ExtentX        =   9551
         _ExtentY        =   10821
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
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6300
      Top             =   6630
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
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
      Height          =   2295
      Index           =   22
      Left            =   3960
      TabIndex        =   36
      Top             =   90
      Width           =   5445
      Begin VB.CommandButton cmdDate_Sim 
         Height          =   315
         Index           =   1
         Left            =   4920
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   1440
         Width           =   420
      End
      Begin VB.CommandButton cmdDate_Sim 
         Height          =   315
         Index           =   0
         Left            =   2760
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   1440
         Width           =   420
      End
      Begin VB.ComboBox cboBudgetEquipMonth 
         Height          =   315
         Left            =   1440
         TabIndex        =   37
         Top             =   720
         Width           =   1095
      End
      Begin MSMask.MaskEdBox mskDate_Sim 
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   40
         Top             =   1440
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDate_Sim 
         Height          =   315
         Left            =   1440
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   1080
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "ตุลาคม พ.ศ. 2552"
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtYear_Sim 
         Height          =   315
         Left            =   1440
         TabIndex        =   42
         Top             =   360
         Width           =   975
         _ExtentX        =   1720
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
      Begin MSMask.MaskEdBox mskDate_Sim 
         Height          =   315
         Index           =   1
         Left            =   3600
         TabIndex        =   43
         Top             =   1440
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEngineCode_102_from 
         Height          =   315
         Left            =   1440
         TabIndex        =   44
         Top             =   1800
         Width           =   975
         _ExtentX        =   1720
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
      Begin EMS.SmartTextBox txtEngineCode_102_To 
         Height          =   315
         Left            =   3000
         TabIndex        =   45
         Top             =   1800
         Width           =   975
         _ExtentX        =   1720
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
      Begin VB.Label Label54 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   2520
         TabIndex        =   51
         Top             =   1800
         Width           =   375
      End
      Begin VB.Label Label49 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   50
         Top             =   1800
         Width           =   1215
      End
      Begin VB.Label Label53 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3120
         TabIndex        =   49
         Top             =   1440
         Width           =   375
      End
      Begin VB.Label Label52 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "วันที่จาก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   48
         Top             =   1440
         Width           =   1095
      End
      Begin VB.Label Label51 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   47
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label50 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   240
         TabIndex        =   46
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Label Label102 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Caption         =   "เลขที่เช็ค"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   255
      Top             =   0
      Width           =   1095
   End
End
Attribute VB_Name = "frmACCS360"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS360"
Private Const SCREEN_ID = "ACCS360"
Private Const TITLE_NAME = "รายงานในระบบเบิกจ่ายเงิน"
Private Const CONST_REPORT_101 = 0
Private Const CONST_REPORT_102 = 1
Private Const CONST_REPORT_103 = 2
Private Const CONST_REPORT_104 = 3
Private Const CONST_REPORT_105 = 4
Private Const CONST_REPORT_106 = 5
Private Const CONST_REPORT_107 = 6

'*********** COMBO BOOK BANK TYPE ***********
Private Const INDEX_BOOK_BANK_TYPE_R309 As Integer = 0
Private Const INDEX_BOOK_BANK_TYPE_R316 As Integer = 1

Private rpt As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode           As Long
Private mstrBuget_type     As String
Private StrService_Opt     As String
Dim FlagLoad_Record        As Boolean
Private mOrgId             As String
Private mOrgcodeF123       As String
Private mOrgcodeF104_fr    As String
Private mOrgcodeF104_to    As String
Private mrecord_code()     As String
Private mCurent_key_Report As String
Private mrecord_id         As String
Private Type TypeRecord
   REG_TYPE_ID As String
   REG_TYPE_CODE As String
   REG_TYPE_NAME As String
End Type
Private mArRecord() As TypeRecord
Private Const mConstMachineFormat13 = "__-_____-____-__"
Private mDoh_ID      As String
Private marrBookBank As CgrdArray
Dim FlagSelectRpt    As Boolean
Dim mSCREEN_id       As String
Dim mCon_id          As String

Private Sub ClearMaskDate(idxFrom As Long, Optional idxTo As Long = -1)
   On Error GoTo ErrHandle

   If Not mskDate(idxFrom) Is Nothing Then
      mskDate(idxFrom).Text = gConstMskDate
   End If
   
   If idxTo >= 0 Then
      If Not mskDate(idxTo) Is Nothing Then
         mskDate(idxFrom).Text = gConstMskDate
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearAll", gErrhandler.LastErrMsg
End Sub

Private Sub cboBorrowName_Change()
   On Error GoTo ErrHandle
   
   Dim strTmp As String
   
   strTmp = cboBorrowName.CardID
   txtCardIdAccr320.Text = IIf(Len(strTmp) = 0, gConstCardIDFormat, Format_CardID(strTmp))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBorrowName_Click()
   On Error GoTo ErrHandle
   
   Dim strTmp As String
   
   'txtBorrowPos.Text = cboBorrowName.Text2
   strTmp = cboBorrowName.CardID
   txtCardIdAccr320.Text = IIf(Len(strTmp) = 0, gConstCardIDFormat, Format_CardID(strTmp))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOfficerName_Change()
   On Error GoTo ErrHandle
   
   txtOfficerPos.Text = cboOfficerName.Position
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficerName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOfficerName_Click()
   On Error GoTo ErrHandle

   txtOfficerPos.Text = cboOfficerName.Position
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficerName_Click")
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
      txtToFile.Text = gAppPathReport & mCurent_key_Report & ".csv" 'treeReport.SelectedItem.Key & ".txt"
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

Private Sub cmdCalen_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate.Item(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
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
   'On Error GoTo ErrHandle
   'Dim Frm As frmEMSS127
   '
   '   Set Frm = New frmEMSS127
   '   Load Frm
   '
   '   Frm.Show vbModal
   '   If Not Frm.SelectCancel Then
   '      txtCon_no.Text = Frm.gCONID
   '   End If
   '   Unload Frm
   '   mLock.UnlockUI
   '   If txtCon_no.Enabled Then txtCon_no.SetFocus
   '   Set Frm = Nothing
   '   mLock.LockUI
   '
   '' Debug.Print "cmdCon_no_Click#2", treeReport.SelectedItem.Text
   ''   Debug.Print "me.Enabled =", Me.Enabled
   'BEFORE_EXIT:
   '   Exit Sub
   'ErrHandle:
   '   Call gErrhandler.LogError(MODULE_NAME, "MyCmdCon_noClick")
   '   Err.Raise gErrhandler.LastErrNo, "MyCmdCon_noClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Sim_Click(Index As Integer)
   On Error GoTo ErrHandle

   Call ClickCalendar(mskDate_Sim(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Sim_Click")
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

Private Sub cmdFind_Click()
   On Error GoTo ErrHandle
   Call OnCmdOrgClick(mskOrgF301, txtOrgNameF301)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg306_Click(Index As Integer)
   On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCodeR306(Index), txtOrgNameR306(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg306_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdOrg306_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgR328_Click()
   On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCodeR328, txtOrgNameR328)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgR328_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgR302_Click()
   On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrgCodeR302, txtOrgNameR302)
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPreview_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Debug.Print "cmdPreview_Click", treeReport.SelectedItem.Text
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
      Call GetResMsg(0, GetMsg(Missing_Data, " Path File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
   '#############  Load Form Preview ################
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   
   '#############  save file ################
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   '#############  Preview report  ################
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
   
   If rpt.Previews(mErrCode) Then
      If Not mCurent_key_Report = "ACCR326" Then
         Call Openform_Child(frmPreview, frmMain.hWnd, True)
      ElseIf Not mErrCode = RET_DATA_NOT_FOUND Then
         Call GetResMsg(0, GetMsg(Export_Complete, "ทะเบียนคุมฎีกาเบิกจ่าย"), "", vbInformation, MSG_TITLE_INFORMATION)
      End If
   End If
   '############# show report  ################
   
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

   Debug.Print "cmdPrint_Click", treeReport.SelectedItem.Text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   '#############  validate report  ################
   If Not Validate_date_Preview Then
      GoTo BEFORE_EXIT
   End If
   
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
   '#############  Load Form Preview ################
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP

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

Private Function Validate_date_Preview() As Boolean
   Validate_date_Preview = False
   Dim cClsOrg       As clsOrg
   Dim enErrType     As Enum_ErrorType
   Dim idxMaskDateFr As Integer
   Dim idxMaskDateTo As Integer

   Dim ErrFromTo     As Enum_ErrorType

   Set cClsOrg = New clsOrg

   Select Case mCurent_key_Report '
         '===================================================================
      Case "ACCF301"
      
         If Not AccValidate_TextBox_FromTo(txtReqNoF301, txtReqNo_To, "เลขที่ฎีกา (จาก)", "เลขที่ฎีกา (ถึง)", True, False, TextBoxStyle_String, enErrType) Then
            mLock.UnlockUI
            Select Case enErrType
               Case ERR_TYPE_FROM
                  If txtReqNoF301.Enabled Then
                     txtReqNoF301.SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
      
      Case "ACCF302"
      
         If Not AccValidate_TextBox_FromTo(txtReqNoF301, txtReqNo_To, "เลขที่ฎีกา (จาก)", "เลขที่ฎีกา (ถึง)", True, False, TextBoxStyle_String, enErrType) Then
            mLock.UnlockUI
            Select Case enErrType
               Case ERR_TYPE_FROM
                  If txtReqNoF301.Enabled Then
                     txtReqNoF301.SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
   
      Case "ACCR301"
      
         If Not Global_Validate_OrgCode(mskOrgCodeR312, txtOrgNameR312, Label34.Caption, True) Then
            mLock.UnlockUI
            If mskOrgCodeR312.Enabled Then mskOrgCodeR312.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(18), mskDate(19), "วันที่ขอเบิก(จาก)", "วันที่ขอเบิก(ถึง)", True, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               If mskDate(18).Enabled Then mskDate(18).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               If mskDate(19).Enabled Then mskDate(19).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         '===================================================================
               
      Case "ACCR302", "ACCR326"
         If Not Global_Validate_OrgCode(mskOrgCodeR302, txtOrgNameR302, "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrgCodeR302.Enabled Then mskOrgCodeR302.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(cboYearAccr302.Text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If cboYearAccr302.Enabled Then cboYearAccr302.SetFocus
            GoTo BEFORE_EXIT
         End If
        
'        If mCurent_key_Report = "ACCR326" Then
            If Trim$(cboMonthAccr302.Text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cboMonthAccr302.Enabled Then cboMonthAccr302.SetFocus
               GoTo BEFORE_EXIT
            End If
'        Else
'            If Trim$(cboMonthAccr302_2.Text) = "" Then
'               Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               mLock.UnlockUI
'               If cboMonthAccr302_2.Enabled Then cboMonthAccr302_2.SetFocus
'               GoTo BEFORE_EXIT
'            End If
'        End If
        
         If mCurent_key_Report = "ACCR326" And Trim$(txtToFile.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ที่อยู่นำออกไฟล์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If chkToFile.Visible And chkToFile.Enabled Then
               chkToFile.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
                  
         '===================================================================
                  
      Case "ACCR303"
         If Not Global_Validate_OrgCode(mskOrgCodeR303, txtOrgNameR303, "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrgCodeR303.Enabled Then mskOrgCodeR303.SetFocus
            GoTo BEFORE_EXIT
         End If
                                 
         If Not AccValidate_Date(mskDate(2), "วันที่สั่งจ่ายเช็ค", True) Then
            mLock.UnlockUI
            mskDate(2).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(29).Text = gConstMskDate Then
            mskDate(29).Text = mskDate(2).Text
         End If
         
         If Not AccValidate_Date(mskDate(29), "ถึง", True) Then
            mLock.UnlockUI
            mskDate(29).SetFocus
            GoTo BEFORE_EXIT
         End If
                 
         '===================================================================
                 
      Case "ACCR304"
         If Not Global_Validate_OrgCode(mskOrgCodeR304, txtOrgNameR304, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR304.SetFocus
            GoTo BEFORE_EXIT
         End If
                                       
         If cboMonthAccr304.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboMonthAccr304.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Len(txtYearAccr304.Text) <> 4 Then
            If Len(txtYearAccr304.Text) = 0 Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            ElseIf Len(txtYearAccr304.Text) <> 4 Then
               Call GetResMsg(0, GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            End If
            mLock.UnlockUI
            If txtYearAccr304.Enabled Then txtYearAccr304.SetFocus
            GoTo BEFORE_EXIT
         End If
                 
         '===================================================================
      Case "ACCR305"
         If Not Global_Validate_OrgCode(mskOrgCodeR305, txtOrgNameR305, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR305.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(4).Text = gConstMskDate And Trim$(txtReqnoAccr305.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่รับเอกสาร หรือ เลขที่ฎีกา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(4).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo(mskDate(4).Text, mskDate(5).Text, "วันที่เริ่มรับเอกสาร", "ถึง") Then
            mLock.UnlockUI
            mskDate(4).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(5).Text = gConstMskDate Then mskDate(5).Text = mskDate(4).Text
         
         If Not AccValidate_Date(mskDate(4), "วันที่เริ่มรับเอกสาร", False) Then
            mLock.UnlockUI
            mskDate(4).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskDate(5), "วันที่ถึง", False) Then
            mLock.UnlockUI
            mskDate(5).SetFocus
            GoTo BEFORE_EXIT
         End If
         '===================================================================
                  
      Case "ACCR306"
'         If Not Global_Validate_OrgCode(mskOrgCodeR306(0), txtOrgNameR306(0), "หน่วยงาน", False) Then
'            mLock.UnlockUI
'            mskOrgCodeR306.SetFocus
'            GoTo BEFORE_EXIT
'         End If
         
         If mskOrgCodeR306(0).Text <> gConstOrgFormat And mskOrgCodeR306(1).Text = gConstOrgFormat Then
            mskOrgCodeR306(1).Text = mskOrgCodeR306(0).Text
            txtOrgNameR306(1).Text = txtOrgNameR306(0).Text
         End If
         
        If Not Global_Validate_OrgCode_FromTo(mskOrgCodeR306(0), mskOrgCodeR306(1), txtOrgNameR306(0), txtOrgNameR306(1), False, , "หน่วยงานจาก", "หน่วยงานถึง") Then
            mLock.UnlockUI
            mskOrgCodeR306(0).SetFocus
            GoTo BEFORE_EXIT
        End If
         
         
         If mskDate(3).Text = gConstMskDate Then mskDate(3).Text = mskDate(8).Text
         If txtReqnotoAccr306.Text = "" Then txtReqnotoAccr306.Text = txtReqnofromAccr306.Text
         If mskDate(7).Text = gConstMskDate Then mskDate(7).Text = mskDate(6).Text
         
         If mskDate(6).Text = gConstMskDate And mskDate(8).Text = gConstMskDate And Trim$(txtReqnofromAccr306.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ช่วงวันที่ขอเบิก หรือ ช่วงเลขที่ฎีกา หรือ วันที่ใบสำคัญ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(6).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(6), mskDate(7), "วันที่ขอเบิก(จาก)", "วันที่ขอเบิก(ถึง)", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(6).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(7).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
                  
         If Not AccValidate_Date_FromTo_Ex(mskDate(8), mskDate(3), "วันที่ใบสำคัญ(จาก)", "วันที่ใบสำคัญ(ถึง)", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(8).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(3).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
                           
         '===================================================================
      Case "ACCR307"
         If Not Global_Validate_OrgCode(mskOrgCodeR328, txtOrgNameR328, lblOrgR328.Caption, True) Then
               mLock.UnlockUI
               mskOrgCodeR328.SetFocus
               GoTo BEFORE_EXIT
         End If

         If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่จัดทำเช็ค/วันที่โอนเงิน(จาก)", "วันที่จัดทำเช็ค/วันที่โอนเงิน(ถึง)", True, False, False, enErrType) Then
             If enErrType = ERR_TYPE_FROM Then
                   mLock.UnlockUI
                   mskDate(0).SetFocus
                   GoTo BEFORE_EXIT
             Else
                   mLock.UnlockUI
                   mskDate(1).SetFocus
                   GoTo BEFORE_EXIT
             End If
         End If

         If Not AccValidate_Date(mskDate(0), "วันที่จัดทำเช็ค/วันที่โอนเงิน", False) Then
               mLock.UnlockUI
               mskDate(0).SetFocus
               GoTo BEFORE_EXIT
         End If

         If Not AccValidate_Date(mskDate(1), "วันที่จัดทำเช็ค/วันที่โอนเงิน (ถึง)", False) Then
               mLock.UnlockUI
               mskDate(1).SetFocus
               GoTo BEFORE_EXIT
         End If

         If Not AccValidate_Lengh(txtChequeNoFr.Text, "เลขที่เช็ค (จาก) ", 7, 8, False, True) Then
            mLock.UnlockUI
            If txtChequeNoFr.Enabled Then
               txtChequeNoFr.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If Not AccValidate_Lengh(txtChequeNoTo.Text, "เลขที่เช็ค (ถึง) ", 7, 8, False, True) Then
            mLock.UnlockUI
            If txtChequeNoTo.Enabled Then
               txtChequeNoTo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If txtChequeNoFr.Text = "" And txtChequeNoTo.Text <> "" Then
            MsgBox GetMsg(Missing_Data, "เลขที่เช็ค (จาก) "), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtChequeNoFr.Enabled Then txtChequeNoFr.SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not AccValidate_TextBox_FromTo(txtChequeNoFr, txtChequeNoTo, "เลขที่เช็ค (จาก)", "เลขที่เช็ค (ถึง)", False, False, TextBoxStyle_String, ErrFromTo) Then
            mLock.UnlockUI
            Select Case ErrFromTo
               Case ERR_TYPE_FROM
                  If txtChequeNoFr.Enabled Then txtChequeNoFr.SetFocus
               Case ERR_TYPE_TO
                  If txtChequeNoTo.Enabled Then txtChequeNoTo.SetFocus
            End Select
            GoTo BEFORE_EXIT
         End If

         If mskDate(1).Text = gConstMskDate Then mskDate(1).Text = mskDate(0).Text
         If txtChequeNoTo.Text = "" Then txtChequeNoTo.Text = txtChequeNoFr.Text
                  
         '===================================================================
      Case "ACCR308"
         If Not Global_Validate_OrgCode(mskOrgCodeR308, txtOrgNameR308, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR308.SetFocus
            GoTo BEFORE_EXIT
         End If
          
         If Not AccValidate_Date_FromTo_Ex(mskDate(11), mskDate(10), "วันที่จ่าย(จาก)", "วันที่จ่าย(ถึง)", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(11).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(10).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
          
         If Not AccValidate_Date(mskDate(11), "วันที่จ่าย", False) Then
            mLock.UnlockUI
            mskDate(11).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskDate(10), "วันที่ถึง", False) Then
            mLock.UnlockUI
            mskDate(10).SetFocus
            GoTo BEFORE_EXIT
         End If
          
         If mskDate(11).Text = gConstMskDate And Trim$(txtReqnofromAccr308.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ช่วงวันที่จ่าย หรือ เลขที่ฎีกา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(11).SetFocus
            GoTo BEFORE_EXIT
         End If
                  
         If mskDate(10).Text = gConstMskDate Then mskDate(10).Text = mskDate(11).Text
         If txtReqnotoAccr308.Text = "" Then txtReqnotoAccr308.Text = txtReqnofromAccr308.Text
         
         '===================================================================
      Case "ACCR309"
         If Not Global_Validate_OrgCode(mskOrgCodeR309, txtOrgNameR309, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR309.SetFocus
            GoTo BEFORE_EXIT
         End If
         
        If Not AccValidate_BudgetYear(txtYearAccr309.Text, , True) Then
           mLock.UnlockUI
           If txtYearAccr309.Visible And txtYearAccr309.Enabled Then
              txtYearAccr309.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
         
         If mskDate(12).Text = gConstMskDate And txtChNoFromAccr309.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, " เลขที่เช็ค หรือ ช่วงวันที่สั่งจ่ายเช็ค "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtChNoFromAccr309.SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not AccValidate_Lengh(txtChNoFromAccr309.Text, "เลขที่เช็ค (จาก) ", 7, 8, False, True) Then
           mLock.UnlockUI
           If txtChNoFromAccr309.Enabled Then
              txtChNoFromAccr309.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
   
        If Not AccValidate_Lengh(txtChNoToAccr309.Text, "เลขที่เช็ค (ถึง) ", 7, 8, False, True) Then
           mLock.UnlockUI
           If txtChNoToAccr309.Enabled Then
              txtChNoToAccr309.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If

         If Not AccValidate_TextBox_FromTo(txtChNoFromAccr309, txtChNoToAccr309, "เลขที่เช็ค (จาก)", "เลขที่เช็ค (ถึง)", False, False, TextBoxStyle_String, ErrFromTo) Then
            mLock.UnlockUI
            Select Case ErrFromTo
               Case ERR_TYPE_FROM
                  If txtChNoFromAccr309.Enabled Then txtChNoFromAccr309.SetFocus
               Case ERR_TYPE_TO
                  If txtChNoToAccr309.Enabled Then txtChNoToAccr309.SetFocus
            End Select
            GoTo BEFORE_EXIT
         End If

         If txtChNoToAccr309.Text = "" Then txtChNoToAccr309.Text = txtChNoFromAccr309.Text
         If mskDate(13).Text = gConstMskDate Then mskDate(13).Text = mskDate(12).Text
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(12), mskDate(13), "วันที่สั่งจ่ายเช็ค", "ถึง", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(12).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(13).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
                     
         '===================================================================
      Case "ACCR310"
         If Not Global_Validate_OrgCode(mskOrgCodeR310, txtOrgNameR310, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR310.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtYearAccr310.Text, , True) Then
           mLock.UnlockUI
           If txtYearAccr310.Visible And txtYearAccr310.Enabled Then
              txtYearAccr310.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
               
         If mskDate(14).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(14).SetFocus
            GoTo BEFORE_EXIT
         End If
            
         If Not AccValidate_Date_FromTo_Ex(mskDate(14), mskDate(15), "วันที่ (จาก)", "วันที่ (ถึง)", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(14).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(15).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
            
         If mskDate(15).Text = gConstMskDate Then mskDate(15).Text = mskDate(14).Text
         
         '===================================================================
      Case "ACCR311", "ACCR322"
                  
         If Not Global_Validate_OrgCode(mskOrgCodeR312, txtOrgNameR312, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR312.SetFocus
            GoTo BEFORE_EXIT
         End If
          
         If Not AccValidate_Date_FromTo_Ex(mskDate(18), mskDate(19), "วันที่ทำสัญญา", "ถึง", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(18).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(19).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
                      
         If mskDate(18).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ช่วงวันที่ทำสัญญา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(18).SetFocus
            GoTo BEFORE_EXIT
         End If
          
         If mskDate(19).Text = gConstMskDate Then mskDate(19).Text = mskDate(18).Text
          
         If GetBudgetYear(mskDate(18).Text) <> GetBudgetYear(mskDate(19).Text) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ช่วงวันที่ทำสัญญา", "[ต้องอยู่ในปีงบประมาณเดียวกัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(18).SetFocus
            GoTo BEFORE_EXIT
         End If
         '===================================================================
                  
      Case "ACCR312"
         If Not Global_Validate_OrgCode(mskOrgCodeR312, txtOrgNameR312, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR312.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(18), mskDate(19), "วันที่บันทึกรายการ", "ถึง", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(18).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(19).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
                     
         If mskDate(18).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ช่วงวันที่บันทึกรายการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(18).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(19).Text = gConstMskDate Then mskDate(19).Text = mskDate(18).Text
         '================================================================================
                  
      Case "ACCR313"
         If Not Global_Validate_OrgCode(mskOrgCodeR313, txtOrgNameR313, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR313.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(20).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่รับเงินยืมทดลองจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(20).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(21).Text = gConstMskDate Then mskDate(21).Text = mskDate(20).Text
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(20), mskDate(21), "วันที่รับเงินยืมทดลองจ่าย", "ถึง", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(20).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(21).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
                  
'         If GetBudgetYear(mskDate(20).Text) <> GetBudgetYear(mskDate(21).Text) Then
'            Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่รับเงินยืมทดลองจ่าย", "[ต้องอยู่ในปีงบประมาณเดียวกัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            mskOrgCodeR313.SetFocus
'            GoTo BEFORE_EXIT
'         End If
                  
         If Len(txtYearAccr313.Text) <> 4 Then
            If Len(txtYearAccr313.Text) = 0 Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            ElseIf Len(txtYearAccr313.Text) <> 4 Then
               Call GetResMsg(0, GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            End If
            mLock.UnlockUI
            If txtYearAccr313.Enabled Then txtYearAccr313.SetFocus
            GoTo BEFORE_EXIT
         End If
                  
         '=====================================================================================================
                  
      Case "ACCR314"
         If Not Global_Validate_OrgCode(mskOrgCodeR307, txtOrgNameR307, Label97.Caption, True) Then
            mLock.UnlockUI
            mskOrgCodeR307.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(9).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ตรวจนับเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(9).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskDate(9), "วันที่ตรวจนับเงิน", True) Then
            mLock.UnlockUI
            mskDate(9).SetFocus
            GoTo BEFORE_EXIT
         End If
         '=====================================================================================================
                  
      Case "ACCR315"
          If Not Global_Validate_OrgCode(mskOrgCodeR302, txtOrgNameR302, Label75.Caption, True) Then
            mLock.UnlockUI
            mskOrgCodeR302.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Trim$(cboMonthAccr302.Text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เดือนภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboMonthAccr302.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Len(cboYearAccr302.Text) <> 4 Then
            If Len(cboYearAccr302.Text) = 0 Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ปีภาษี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            ElseIf Len(cboYearAccr302.Text) <> 4 Then
               Call GetResMsg(0, GetMsg(Invalid_Lenght, "ปีภาษี", "4"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            End If
            mLock.UnlockUI
            If cboYearAccr302.Enabled Then cboYearAccr302.SetFocus
            GoTo BEFORE_EXIT
         End If
               
         '==========================================================================
                  
      Case "ACCR316"
         If Not Global_Validate_OrgCode(mskOrgCodeR316, txtOrgNameR316, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR316.SetFocus
            GoTo BEFORE_EXIT
         End If
         
        If Not AccValidate_BudgetYear(txtYearAccr316.Text, , True) Then
           mLock.UnlockUI
           If txtYearAccr316.Visible And txtYearAccr316.Enabled Then
              txtYearAccr316.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
         
         idxMaskDateFr = 23
         idxMaskDateTo = 17
         
         If mskDate(idxMaskDateTo).Text = gConstMskDate Then mskDate(idxMaskDateTo).Text = mskDate(idxMaskDateFr).Text
         
         If Not AccValidate_Date_FromTo(mskDate(idxMaskDateFr).Text, mskDate(idxMaskDateTo).Text, "วันที่นำฝาก", "ถึง", True, False, , ErrFromTo) Then
            mLock.UnlockUI
            Select Case ErrFromTo
               Case Enum_ErrorType.ERR_TYPE_FROM
                  If mskDate(idxMaskDateFr).Visible And mskDate(idxMaskDateFr).Enabled Then
                     mskDate(idxMaskDateFr).SetFocus
                  End If
               Case Enum_ErrorType.ERR_TYPE_TO
                  If mskDate(idxMaskDateTo).Visible And mskDate(idxMaskDateTo).Enabled Then
                     mskDate(idxMaskDateTo).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
         
'         If Not AccValidate_Date_InBudgetYear(mskDate(idxMaskDateFr), txtYearAccr316.Text, "วันที่นำฝาก", True) Then
'            mLock.UnlockUI
'            If mskDate(idxMaskDateFr).Visible And mskDate(idxMaskDateFr).Enabled Then
'               mskDate(idxMaskDateFr).SetFocus
'            End If
'            GoTo BEFORE_EXIT
'         End If
'         If Not AccValidate_Date_InBudgetYear(mskDate(idxMaskDateTo), txtYearAccr316.Text, "ถึง", False) Then
'            mLock.UnlockUI
'            If mskDate(idxMaskDateTo).Visible And mskDate(idxMaskDateTo).Enabled Then
'               mskDate(idxMaskDateTo).SetFocus
'            End If
'            GoTo BEFORE_EXIT
'         End If
          
         If Not AccValidate_Lengh(txtNoreqAccr316.Text, "เลขที่ใบนำฝาก", 0, 20) Then
            mLock.UnlockUI
            If txtNoreqAccr316.Enabled Then txtNoreqAccr316.SetFocus
            GoTo BEFORE_EXIT
         End If
                  
         '============================================================================================
                  
      Case "ACCR317"
         If Not Global_Validate_OrgCode(mskOrgCodeR317, txtOrgNameR317, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR317.SetFocus
            GoTo BEFORE_EXIT
         End If
         
        If Not AccValidate_BudgetYear(txtYearAccr317.Text, , True) Then
           mLock.UnlockUI
           If txtYearAccr317.Visible And txtYearAccr317.Enabled Then
              txtYearAccr317.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
                  
         idxMaskDateFr = 24
         idxMaskDateTo = 26
         If Not AccValidate_Date_FromTo(mskDate(idxMaskDateFr).Text, mskDate(idxMaskDateTo).Text, "วันที่จ่ายเงิน", "ถึง", True, False, , ErrFromTo) Then
            mLock.UnlockUI
            Select Case ErrFromTo
               Case Enum_ErrorType.ERR_TYPE_FROM
                  If mskDate(idxMaskDateFr).Visible And mskDate(idxMaskDateFr).Enabled Then
                     mskDate(idxMaskDateFr).SetFocus
                  End If
               Case Enum_ErrorType.ERR_TYPE_TO
                  If mskDate(idxMaskDateTo).Visible And mskDate(idxMaskDateFr).Enabled Then
                     mskDate(idxMaskDateTo).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
         
'         If Not AccValidate_Date_InBudgetYear(mskDate(idxMaskDateFr), txtYearAccr317.Text, "วันที่จ่ายเงิน", True) Then
'            mLock.UnlockUI
'            If mskDate(idxMaskDateFr).Visible And mskDate(idxMaskDateFr).Enabled Then
'               mskDate(idxMaskDateFr).SetFocus
'            End If
'            GoTo BEFORE_EXIT
'         End If
'         If Not AccValidate_Date_InBudgetYear(mskDate(idxMaskDateTo), txtYearAccr317.Text, "ถึง", False) Then
'            mLock.UnlockUI
'            If mskDate(idxMaskDateTo).Visible And mskDate(idxMaskDateTo).Enabled Then
'               mskDate(idxMaskDateTo).SetFocus
'            End If
'            GoTo BEFORE_EXIT
'         End If
                   
         '=========================================================================
                  
      Case "ACCR318"
         If Not Global_Validate_OrgCode(mskOrgCodeR318, txtOrgNameR318, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR318.SetFocus
            GoTo BEFORE_EXIT
         End If
         
        If Not AccValidate_BudgetYear(txtYearAccr318.Text, , True) Then
           mLock.UnlockUI
           If txtYearAccr318.Visible And txtYearAccr318.Enabled Then
              txtYearAccr318.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If

         idxMaskDateFr = 25
         idxMaskDateTo = 27
         If mskDate(idxMaskDateTo).Text = gConstMskDate Then mskDate(idxMaskDateTo).Text = mskDate(idxMaskDateFr).Text
         
         If Not AccValidate_Date_FromTo(mskDate(idxMaskDateFr).Text, mskDate(idxMaskDateTo).Text, "วันที่รับเงิน", "ถึง", True, False, , ErrFromTo) Then
            mLock.UnlockUI
            Select Case ErrFromTo
               Case Enum_ErrorType.ERR_TYPE_FROM
                  If mskDate(idxMaskDateFr).Visible And mskDate(idxMaskDateFr).Enabled Then
                     mskDate(idxMaskDateFr).SetFocus
                  End If
               Case Enum_ErrorType.ERR_TYPE_TO
                  If mskDate(idxMaskDateTo).Visible And mskDate(idxMaskDateFr).Enabled Then
                     mskDate(idxMaskDateTo).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
         
'         If Not AccValidate_Date_InBudgetYear(mskDate(idxMaskDateFr), txtYearAccr318.Text, "วันที่รับเงิน", True) Then
'            mLock.UnlockUI
'            If mskDate(idxMaskDateFr).Visible And mskDate(idxMaskDateFr).Enabled Then
'               mskDate(idxMaskDateFr).SetFocus
'            End If
'            GoTo BEFORE_EXIT
'         End If
'         If Not AccValidate_Date_InBudgetYear(mskDate(idxMaskDateTo), txtYearAccr318.Text, "ถึง", False) Then
'            mLock.UnlockUI
'            If mskDate(idxMaskDateTo).Visible And mskDate(idxMaskDateTo).Enabled Then
'               mskDate(idxMaskDateTo).SetFocus
'            End If
'            GoTo BEFORE_EXIT
'         End If
         '==========================================================================
                  
      Case "ACCR319"
         If Not Global_Validate_OrgCode(mskOrgCodeR320, txtOrgNameR320, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR320.SetFocus
            GoTo BEFORE_EXIT
         End If
                  
        If Not AccValidate_BudgetYear(txtYearAccr320.Text, , True) Then
           mLock.UnlockUI
           If txtYearAccr320.Visible And txtYearAccr320.Enabled Then
              txtYearAccr320.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
         
         'If Trim$(txtCardIdAccr320.Text) = "" Then
         If Not AccValidate_Lengh(UnFormat_CardID(txtCardIdAccr320.Text), "เลขประจำตัวประชาชน", 13, 13) Then
            mLock.UnlockUI
            txtCardIdAccr320.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDocNoAccr320.Text <> gConstBorrowDocNo And Len(mskDocNoAccr320.Text) <> Len(gConstBorrowDocNo) Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่สัญญาการยืมเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDocNoAccr320.SetFocus
            GoTo BEFORE_EXIT
         End If
                  
         '=====================================================================================
                  
      Case "ACCR320"
         If mskDate(9).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "สิ้นสุด ณ วันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(9).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskDate(9), "สิ้นสุด ณ วันที่", True) Then
            mLock.UnlockUI
            mskDate(9).SetFocus
            GoTo BEFORE_EXIT
         End If
                  
      Case "ACCR321"
         If Not Global_Validate_OrgCode(mskOrgCodeR312, txtOrgNameR312, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR312.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(19).Text = gConstMskDate Then mskDate(19).Text = mskDate(18).Text
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(18), mskDate(19), "วันที่บันทึกรายการ", "ถึง", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(18).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(19).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
                  
         If mskDate(18).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ช่วงวันที่บันทึกรายการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(18).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         '================================================================================
                  
      Case "ACCR321"
         If Not Global_Validate_OrgCode(mskOrgCodeR312, txtOrgNameR312, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR312.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(19).Text = gConstMskDate Then mskDate(19).Text = mskDate(18).Text
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(18), mskDate(19), "วันที่บันทึกรายการ", "ถึง", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(18).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(19).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
                     
         If mskDate(18).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ช่วงวันที่บันทึกรายการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(18).SetFocus
            GoTo BEFORE_EXIT
         End If
                  
         '================================================================================
      Case "ACCR323"
         If Not Global_Validate_OrgCode(mskOrgCodeR311, txtOrgNameR311, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR311.SetFocus
            GoTo BEFORE_EXIT
         End If
            
         If Not AccValidate_Date(mskDate(16), "วันที่", True) Then
            mLock.UnlockUI
            mskDate(16).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(cboOfficerName.Text, "ชื่อผู้รับผิดชอบ", 1, 100) Then
            mLock.UnlockUI
            cboOfficerName.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtOfficerPos.Text, "ตำแหน่ง", 1, 100) Then
            mLock.UnlockUI
            txtOfficerPos.SetFocus
            GoTo BEFORE_EXIT
         End If
        
         '===================================================================
      Case "ACCR324"
         If Not Global_Validate_OrgCode(mskOrgCodeR310, txtOrgNameR310, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR310.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtYearAccr310.Text, , True) Then
           mLock.UnlockUI
           If txtYearAccr310.Visible And txtYearAccr310.Enabled Then
              txtYearAccr310.SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
         
         If mskDate(15).Text = gConstMskDate Then mskDate(15).Text = mskDate(14).Text

         If Not AccValidate_Date_FromTo_Ex(mskDate(14), mskDate(15), "วันที่ (จาก)", "วันที่ (ถึง)", True, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(14).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(15).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
            
         '===================================================================
      Case "ACCR325"
         If Not Global_Validate_OrgCode(mskOrgCodeR310, txtOrgNameR310, "หน่วยงาน", True) Then
            mLock.UnlockUI
            mskOrgCodeR310.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Len(txtYearAccr310.Text) <> 4 Then
            If Len(txtYearAccr310.Text) = 0 Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ปีภาษี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            ElseIf Len(txtYearAccr310.Text) <> 4 Then
               Call GetResMsg(0, GetMsg(Invalid_Lenght, "ปีภาษี", "4"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            End If
            mLock.UnlockUI
            If txtYearAccr310.Enabled Then txtYearAccr310.SetFocus
            GoTo BEFORE_EXIT
         End If

         If mskDate(15).Text = gConstMskDate Then mskDate(15).Text = mskDate(14).Text
 
         If Not AccValidate_Date_FromTo_Ex(mskDate(14), mskDate(15), "วันที่", "ถึง", False, False, False, enErrType) Then
            If enErrType = ERR_TYPE_FROM Then
               mLock.UnlockUI
               mskDate(14).SetFocus
               GoTo BEFORE_EXIT
            Else
               mLock.UnlockUI
               mskDate(15).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
            
        
    '==================================================================
      Case "ACCR327"
      
         If Not usrRptACCR327.ValidateCondition Then GoTo BEFORE_EXIT
         
    '===================================================================
      Case "ACCR328"
         If Not Global_Validate_OrgCode(mskOrgCodeR328, txtOrgNameR328, lblOrgR328.Caption, True) Then
             mLock.UnlockUI
             mskOrgCodeR328.SetFocus
             GoTo BEFORE_EXIT
         End If
      
         If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่จัดทำเช็ค(จาก)", "วันที่จัดทำเช็ค(ถึง)", True, False, False, enErrType) Then
             If enErrType = ERR_TYPE_FROM Then
                   mLock.UnlockUI
                   mskDate(0).SetFocus
                   GoTo BEFORE_EXIT
             Else
                   mLock.UnlockUI
                   mskDate(1).SetFocus
                   GoTo BEFORE_EXIT
             End If
         End If
      
         If Not AccValidate_Date(mskDate(0), "วันที่จัดทำเช็ค", False) Then
             mLock.UnlockUI
             mskDate(0).SetFocus
             GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskDate(1), "วันที่จัดทำเช็ค (ถึง)", False) Then
             mLock.UnlockUI
             mskDate(1).SetFocus
             GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtChequeNoFr.Text, "เลขที่เช็ค (จาก) ", 7, 8, False, True) Then
          mLock.UnlockUI
          If txtChequeNoFr.Enabled Then
             txtChequeNoFr.SetFocus
          End If
          GoTo BEFORE_EXIT
       End If
       
       If Not AccValidate_Lengh(txtChequeNoTo.Text, "เลขที่เช็ค (ถึง) ", 7, 8, False, True) Then
          mLock.UnlockUI
          If txtChequeNoTo.Enabled Then
             txtChequeNoTo.SetFocus
          End If
          GoTo BEFORE_EXIT
       End If

       If txtChequeNoFr.Text = "" And txtChequeNoTo.Text <> "" Then
            MsgBox GetMsg(Missing_Data, "เลขที่เช็ค (จาก) "), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtChequeNoFr.Enabled Then txtChequeNoFr.SetFocus
            GoTo BEFORE_EXIT
      End If

      If Not AccValidate_TextBox_FromTo(txtChequeNoFr, txtChequeNoTo, "เลขที่เช็ค (จาก)", "เลขที่เช็ค (ถึง)", False, False, TextBoxStyle_String, ErrFromTo) Then
         mLock.UnlockUI
         Select Case ErrFromTo
            Case ERR_TYPE_FROM
               If txtChequeNoFr.Enabled Then txtChequeNoFr.SetFocus
            Case ERR_TYPE_TO
               If txtChequeNoTo.Enabled Then txtChequeNoTo.SetFocus
         End Select
         GoTo BEFORE_EXIT
      End If

      If mskDate(1).Text = gConstMskDate Then mskDate(1).Text = mskDate(0).Text
      If txtChequeNoTo.Text = "" Then txtChequeNoTo.Text = txtChequeNoFr.Text

      '===================================================================
      Case "ACCR329"
         If Not Global_Validate_OrgCode(mskOrgCodeR307, txtOrgNameR307, Label97.Caption, True) Then
            mLock.UnlockUI
            mskOrgCodeR307.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(9).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ประจำวันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDate(9).SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskDate(9), "ประจำวันที่", True) Then
            mLock.UnlockUI
            mskDate(9).SetFocus
            GoTo BEFORE_EXIT
         End If
       
       '===================================================================
   End Select

   Validate_date_Preview = True
BEFORE_EXIT:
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
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command10_Click()
   On Error GoTo ErrHandle
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg

   Call OnCmdOrgClick(mskOrgCodeR309, txtOrgNameR309, cOrg)
   Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R309), cOrg.ORG_CENTER)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command11_Click()
   On Error GoTo ErrHandle
   Call OnCmdOrgClick(mskOrgCodeR310, txtOrgNameR310)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command12_Click()
   On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrgCodeR311, txtOrgNameR311)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command13_Click()
   On Error GoTo ErrHandle
   Call OnCmdOrgClick(mskOrgCodeR312, txtOrgNameR312)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command14_Click()
   On Error GoTo ErrHandle
   Call OnCmdOrgClick(mskOrgCodeR313, txtOrgNameR313)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command17_Click()
   On Error GoTo ErrHandle
   
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg

   Call OnCmdOrgClick(mskOrgCodeR316, txtOrgNameR316)
   Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R316), cOrg.ORG_CENTER)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command18_Click()
   On Error GoTo ErrHandle
   Call OnCmdOrgClick(mskOrgCodeR317, txtOrgNameR317)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command19_Click()
   On Error GoTo ErrHandle
   Call OnCmdOrgClick(mskOrgCodeR318, txtOrgNameR318)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command21_Click()
   On Error GoTo ErrHandle
   Call OnCmdOrgClick(mskOrgCodeR320, txtOrgNameR320)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command22_Click()
   'On Error GoTo ErrHandle
   'Dim Frm As frmACCS143
   'Set Frm = New frmACCS143
   'Frm.Show vbModal
   'If Not Frm.SelectCancel Then
   '   txtOrg_Desc.Item(4).Text = Frm.gName & " " & Frm.gSurName
   '   mLock.UnlockUI
   ''   If txtOrg_Desc.Item(1).Enabled Then txtOrg_Desc.Item(1).SetFocus
   'End If
   '
   'Unload Frm
   '
   'BEFORE_EXIT:
   '   Exit Sub
   'ErrHandle:
   '   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   '   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command26_Click()
   On Error GoTo ErrHandle
   Dim frm As frmACCS143
   Set frm = New frmACCS143
   frm.Show vbModal

BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command4_Click()
   On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrgCodeR303, txtOrgNameR303)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command5_Click()
   On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrgCodeR304, txtOrgNameR304)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command6_Click()
   On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrgCodeR305, txtOrgNameR305)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command8_Click()
   On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrgCodeR307, txtOrgNameR307)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command9_Click()
   On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrgCodeR308, txtOrgNameR308)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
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

Private Sub LoadCbo()
   On Error GoTo ErrHandle

   Dim i As Long
   
   Call LoadComboMonth(cboMonthAccr302)
'   Call LoadCboBookBank(cboBookBankR303, marrBookBank, "")
   'Call LoadComboBudgetMonth(cboMonthAccr304)
   Call LoadComboMonth(cboMonthAccr304)
'   Call LoadCboBookBank(cboBookBankR304, marrBookBank, "")

   
'   cboBorrowName.Clone = gCboOfficer
'   cboBorrowName.LockLevel = cbsOffice
   
'   cboOfficerName.Clone = gCboOfficer
'   cboOfficerName.LockLevel = cbsOffice
   
   cboRequestType.Clear
   Call cboRequestType.AddItem(REQUEST_TYPE_1_DESC)
   Call cboRequestType.AddItem(REQUEST_TYPE_2_DESC)
   Call cboRequestType.AddItem("ทั้งหมด")
   
   cboStatus306.Clear
   Call cboStatus306.AddItem("ใช้งาน")
   Call cboStatus306.AddItem("ยกเลิก")
   Call cboStatus306.AddItem("ทั้งหมด")
   
   cboReqType.Clear
   Call cboReqType.AddItem(REQUEST_TYPE_1_DESC)
   Call cboReqType.AddItem(REQUEST_TYPE_2_DESC)
   Call cboReqType.AddItem("ทั้งหมด")
   
   cboSrhType.Clear
   Call cboSrhType.AddItem("ทั้งหมด")
   Call cboSrhType.AddItem("รับ")
   Call cboSrhType.AddItem("จ่าย")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCbo")
   Err.Raise gErrhandler.LastErrNo, "LoadCbo", gErrhandler.LastErrMsg
End Sub

Private Sub Init_cmdDateIcon()
   On Error GoTo ErrHandle
'   Dim i As Long
   Dim btn As CommandButton

   txtDate_Sim.Enabled = False
   With cmdDate_Sim
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
'   With cmdCalen
'      For i = 0 To .count - 1
'         If Not .Item(i) Is Nothing Then
'            .Item(i).Picture = LoadResPicture("CALENDAR", 0)
'         End If
'      Next i
'   End With

   For Each btn In cmdCalen
      btn.Picture = LoadResPicture("CALENDAR", 0)
   Next btn
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCbo")
   Err.Raise gErrhandler.LastErrNo, "LoadCbo", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim i As Long
   
   Call InitForm_Style(Me, True, True)
   Call Init_cmdDateIcon
   
   mSCREEN_id = SCREEN_ID & "-" & gCurrBudgetEquipType
   Call SetHideFra
   For i = 1 To 12
      'cboMonth.AddItem LongMonthTH(i)
   Next i
   
   '//***  แยกเงื่อนไขขอ Report
   Select Case Trim(frmMain.lblBudEquipType.Caption)
      Case "งานเงินทุนหมุนเวียน" 'งานเงินทุน
         Call LoadReportIn_Buget
   End Select
   
   '  Call SetUI_Frmload
   Call LoadCbo
   
   FlagSelectRpt = False
   cmdPreview.Enabled = False
   cmdPrint.Enabled = False
   chkToFile.Enabled = False
   txtToFile.Locked = True
   cmdToFile.Enabled = False
   
   Call SetTreePermission(SCREEN_ID, treeReport)
   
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

'//** งานเงินทุน
Private Sub LoadReportIn_Buget()
   On Error GoTo ErrHandle
   Dim i As Integer
   
   Call SetHideFra
   i = 0
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "ACCS360", "รายงานในระบบเบิกจ่ายเงิน"
   With treeReport
      '2****
      .Nodes.Add "ACCS360", tvwChild, "ACCF301", (i + 1) & ".แบบแนบฎีกาแสดงรายการภาษี"
      i = i + 1

      '*** รายงานค่าเสื่อมแยกตามหน่วยงาน
      .Nodes.Add "ACCS360", tvwChild, "ACCF302", (i + 1) & ".หนังสือรับรองการหักภาษี ณ ที่จ่าย"
      i = i + 1

      '4****
      .Nodes.Add "ACCS360", tvwChild, "ACCR301", (i + 1) & ".รายงานสรุปขอเบิกรายวัน"
      i = i + 1

      '5***
      .Nodes.Add "ACCS360", tvwChild, "ACCR302", (i + 1) & ".รายงานสรุปขอเบิกรายเดือน"
      i = i + 1

      '6***
      .Nodes.Add "ACCS360", tvwChild, "ACCR303", (i + 1) & ".รายงานสรุปรายการเช็ครายวัน"
      i = i + 1

      '7***
      .Nodes.Add "ACCS360", tvwChild, "ACCR304", (i + 1) & ".รายงานสรุปรายการเช็ครายเดือน"
      i = i + 1
      
      '13*** 11/02/2006
      .Nodes.Add "ACCS360", tvwChild, "ACCR310", (i + 1) & ".รายงานรายละเอียดการรับจ่ายเงินประจำวัน"
      i = i + 1

      '4****
      .Nodes.Add "ACCS360", tvwChild, "ACCR315", (i + 1) & ".รายงานภาษีซื้อ"
      i = i + 1
      
      .Nodes.Add "ACCS360", tvwChild, "ACCR320", (i + 1) & ".รายงานค่าใช้จ่ายเบิกตามฎีกา"
      i = i + 1
      
      .Nodes.Add "ACCS360", tvwChild, "ACCR323", (i + 1) & ".รายงานฐานะเงินทดรองจ่าย"
      i = i + 1
            
      .Nodes.Add "ACCS360", tvwChild, "ACCR325", (i + 1) & ".สรุปหนังสือรับรองภาษีหัก ณ ที่จ่าย"
      i = i + 1

      '8*** 07/10/2004
      .Nodes.Add "ACCS360", tvwChild, "ACCR305", (i + 1) & ".ทะเบียนคุมใบสำคัญจ่าย/ใบจัดซื้อจัดจ้าง"
      i = i + 1

      '9*** 07/10/2004
      .Nodes.Add "ACCS360", tvwChild, "ACCR306", (i + 1) & ".ทะเบียนคุมฎีกาเบิก"
      i = i + 1
      
      '11*** 07/10/2004
      .Nodes.Add "ACCS360", tvwChild, "ACCR308", (i + 1) & ".ทะเบียนคุมฎีกาจ่าย"
      i = i + 1
      
      .Nodes.Add "ACCS360", tvwChild, "ACCR326", (i + 1) & ".ทะเบียนคุมฎีกาเบิกจ่าย"
      i = i + 1

      '10*** 07/10/2004
      .Nodes.Add "ACCS360", tvwChild, "ACCR307", (i + 1) & ".ทะเบียนคุมเช็ค / โอนเงิน"
      i = i + 1
      
      .Nodes.Add "ACCS360", tvwChild, "ACCR328", (i + 1) & ".ทะเบียนคุมจ่ายเช็ค"
      i = i + 1
  
    '14*** 11/02/2006
      .Nodes.Add "ACCS360", tvwChild, "ACCR311", (i + 1) & ".ทะเบียนคุมสัญญาการยืมเงิน"
      i = i + 1

      .Nodes.Add "ACCS360", tvwChild, "ACCR312", (i + 1) & ".ทะเบียนคุมเงินทดรองจ่าย"
      i = i + 1
      
     .Nodes.Add "ACCS360", tvwChild, "ACCR321", (i + 1) & ".ทะเบียนคุมเงินทดรองราชการ (EF26)"
      i = i + 1

      .Nodes.Add "ACCS360", tvwChild, "ACCR322", (i + 1) & ".ทะเบียนรับหนังสือเงินยืม"
      i = i + 1

      .Nodes.Add "ACCS360", tvwChild, "ACCR324", (i + 1) & ".ทะเบียนคุมหลักฐานการขอเบิก"
      i = i + 1

      .Nodes.Add "ACCS360", tvwChild, "ACCR327", (i + 1) & ".ทะเบียนคุมใบสำคัญนำส่งเงินนอกงบประมาณ"
      i = i + 1

      .Nodes.Add "ACCS360", tvwChild, "ACCR329", (i + 1) & ".ทะเบียนคุมการรับ  -  จ่ายเงินสด"
       i = i + 1
  
      '12***
      .Nodes.Add "ACCS360", tvwChild, "ACCR309", (i + 1) & ".ใบสั่งจ่ายเช็ค (EF1)"
      i = i + 1

   '5***
      .Nodes.Add "ACCS360", tvwChild, "ACCR316", (i + 1) & ".ใบนำฝากธนาคาร (EF3)"
      i = i + 1

      '6***
      .Nodes.Add "ACCS360", tvwChild, "ACCR317", (i + 1) & ".ใบสำคัญเงินสดจ่าย (EF6)"
      i = i + 1

      '7***
      .Nodes.Add "ACCS360", tvwChild, "ACCR318", (i + 1) & ".ใบสำคัญเงินสดรับ (EF8)"
      i = i + 1
      
      '*** รายงานค่าเสื่อมแยกตามหน่วยงาน
      .Nodes.Add "ACCS360", tvwChild, "ACCR313", (i + 1) & ".ใบสำคัญเงินรองจ่าย (EF13)"
      i = i + 1

      .Nodes.Add "ACCS360", tvwChild, "ACCR319", (i + 1) & ".บัญชีย่อยลูกหนี้เงินรองจ่าย (EF23)"
      i = i + 1
      
      '3****
      .Nodes.Add "ACCS360", tvwChild, "ACCR314", (i + 1) & ".รายงานเงินคงเหลือประจำวัน (EF28)"
      i = i + 1

      treeReport.Nodes(1).Expanded = True
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReportIn_Buget")
   Err.Raise gErrhandler.LastErrNo, "LoadReportIn_Buget", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmACCS360 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrgid104_GotFocus(Index As Integer)
   On Error GoTo ErrHandle

   '   If Trim$(mskOrgid104(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid104(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgid104_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR306_Change(Index As Integer)
   On Error GoTo ErrHandle

   txtOrgNameR306(Index).Text = ""

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR306_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR306_KeyPress(Index As Integer, KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(cOrg, mskOrgCodeR306(Index)) Then GoTo BEFORE_EXIT
   txtOrgNameR306(Index).Text = cOrg.ORG_NAME

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR306_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR328_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR328.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR328_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR328_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR328) Then GoTo BEFORE_EXIT
   txtOrgNameR328.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR328_KeyPress")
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

Private Sub SetHideFra()
   On Error GoTo ErrHandle
   Dim i As Integer
   
   fraCondition.Visible = False
   franame.Visible = True
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHideFra")
   Err.Raise gErrhandler.LastErrNo, "SetHideFra", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
   On Error GoTo ErrHandle
   
   Dim ctrl As control

   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Public Sub SetTreePermission(ByVal ScreenID As String, _
                             treeReport As TreeView, _
                             Optional ByVal pCurrBudgetEquipType As String)
   On Error GoTo ErrHandle
   Dim i            As Long
   Dim j            As Long
   Dim Permission() As Type_Permission
   
   If Not CHECK_PERMISSION Then GoTo BEFORE_EXIT
   If Len(ScreenID) = 0 Then GoTo BEFORE_EXIT
   
   Call SEC_GetPermission(ScreenID, Permission)

   For i = 1 To treeReport.Nodes.count
      treeReport.Nodes.Item(i).tag = gPERMISSION_DISABLED 'Error , Not found
      For j = 1 To UBound(Permission)
         If Permission(j).ObjectCode = (treeReport.Nodes.Item(i).Key & pCurrBudgetEquipType) Then
            treeReport.Nodes.Item(i).tag = Permission(j).status 'Found
            Exit For
         End If
      Next j
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTreePermission")
   Err.Raise gErrhandler.LastErrNo, "SetTreePermission", gErrhandler.LastErrMsg
End Sub

Private Sub SetPostion(frme As VB.Frame)
   On Error GoTo ErrHandle
   frme.Top = 250
   frme.Left = 70
   frme.BackColor = &HC0FFFF
   frme.Caption = ""
   frme.Width = 5775
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPostion")
   Err.Raise gErrhandler.LastErrNo, "SetPostion", gErrhandler.LastErrMsg
End Sub

Private Sub TreenReportClick()
   On Error GoTo ErrHandle
  
   'ซ่อน
   Call SetHideFra
   Call ClearAll
   mCurent_key_Report = treeReport.SelectedItem.Key
   chkToFile.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPreview.Caption = "ตัวอย่างก่อนพิมพ์"
   
   ACCR102.Visible = False
   ACCR102.Height = 735
   frmACCF301.Visible = False
   frmACCF301.Height = 1155
   frmACCR328.Visible = False
   frmACCR328.Height = 1815
   frmACCR302.Visible = False
   frmACCR302.Height = 1215
   frmACCR303.Visible = False
   frmACCR303.Height = 1545
   frmACCR304.Visible = False
   frmACCR304.Height = 1545
   frmACCR305.Visible = False
   frmACCR305.Height = 1695
   frmACCR306.Visible = False
   frmACCR306.Height = 2955
   frmACCR307.Visible = False
   frmACCR307.Height = 1155
   frmACCR308.Visible = False
   frmACCR308.Height = 2265
   frmACCR309.Visible = False
   frmACCR309.Height = 2365
   frmACCR310.Visible = False
   frmACCR310.Height = 1815
   frmACCR311.Visible = False
   frmACCR311.Height = 2115
   frmACCR312.Visible = False
   frmACCR312.Height = 1215
   frmACCR313.Visible = False
   frmACCR313.Height = 1800
   frmACCR316.Visible = False
   frmACCR316.Height = 2185 '1545
   frmACCR317.Visible = False
   frmACCR317.Height = 1635 '1155
   frmACCR318.Visible = False
   frmACCR318.Height = 1635 '1155
   frmACCR319.Visible = False
   frmACCR319.Height = 2235
   frmACCR322.Visible = False
   frmACCR322.Height = 1185
   
   usrRptACCR327.Visible = False
   usrRptACCR327.Height = 2355
         
   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
   
      Case "ACCF301", "ACCF302"
         fraCondition.Visible = True
         frmACCF301.Visible = True
         Call SetPostion(frmACCF301)
         mLock.UnlockUI
         mskOrgF301.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgF301.tag = gUser.ORG_ID
         txtOrgNameF301.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgF301.Enabled = False
            txtOrgNameF301.Enabled = False
            cmdFind.Enabled = False
            txtReqNoF301.SetFocus
            Else: mskOrgF301.SetFocus
         End If
         
      Case "ACCR301"
         fraCondition.Visible = True
         frmACCR312.Visible = True
         Call SetPostion(frmACCR312)
         mLock.UnlockUI
         labDateCondition.Caption = "วันที่ขอเบิก"
         mskOrgCodeR312.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR312.tag = gUser.ORG_ID
         txtOrgNameR312.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR312.Enabled = False
            txtOrgNameR312.Enabled = False
            Command13.Enabled = False
            mskDate(18).SetFocus
            Else: mskOrgCodeR312.SetFocus
         End If
         
      Case "ACCR302", "ACCR326"
      
         If mCurent_key_Report = "ACCR326" Then
            cmdPrint.Enabled = False
            cmdPreview.Caption = "นำลงไฟล์"
         End If
      
         fraCondition.Visible = True
         frmACCR302.Visible = True
         Call SetPostion(frmACCR302)
         mLock.UnlockUI
         Label74.ForeColor = &HFF0000
         Label73.Caption = "ปี"
         Label74.Caption = "เดือน"
         mskOrgCodeR302.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR302.tag = gUser.ORG_ID
         txtOrgNameR302.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR302.Enabled = False
            txtOrgNameR302.Enabled = False
            cmdOrgR302.Enabled = False
            cboYearAccr302.SetFocus
            Else: mskOrgCodeR302.SetFocus
         End If

         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR302.Enabled = False
            txtOrgNameR302.Enabled = False
            cmdOrgR302.Enabled = False
         End If
         
      Case "ACCR303"
         fraCondition.Visible = True
         ACCR102.Visible = False
         frmACCR303.Visible = True
         Call SetPostion(frmACCR303)
         mLock.UnlockUI
         mskOrgCodeR303.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR303.tag = gUser.ORG_ID
         txtOrgNameR303.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR303.Enabled = False
            txtOrgNameR303.Enabled = False
            Command4.Enabled = False
            mskDate(2).SetFocus
            Else: mskOrgCodeR303.SetFocus
         End If
         
          Call LoadCboBookBank(cboBookBankR303, marrBookBank, "", gUser.ORG_ID)
          
      Case "ACCR304"
         fraCondition.Visible = True
         frmACCR304.Visible = True
         Call SetPostion(frmACCR304)
         mLock.UnlockUI
         mskOrgCodeR304.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR304.tag = gUser.ORG_ID
         txtOrgNameR304.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR304.Enabled = False
            txtOrgNameR304.Enabled = False
            Command5.Enabled = False
            cboMonthAccr304.SetFocus
            Else: mskOrgCodeR304.SetFocus
         End If
         
         Call LoadCboBookBank(cboBookBankR304, marrBookBank, "", gUser.ORG_ID)
         
      Case "ACCR305"
         fraCondition.Visible = True
         frmACCR305.Visible = True
         Call SetPostion(frmACCR305)
         mLock.UnlockUI
         mskOrgCodeR305.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR305.tag = gUser.ORG_ID
         txtOrgNameR305.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR305.Enabled = False
            txtOrgNameR305.Enabled = False
            Command6.Enabled = False
            mskDate(4).SetFocus
            Else: mskOrgCodeR305.SetFocus
         End If
         
      Case "ACCR306"
         fraCondition.Visible = True
         frmACCR306.Visible = True
         Call SetPostion(frmACCR306)
         mLock.UnlockUI
         mskOrgCodeR306(0).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR306(0).tag = gUser.ORG_ID
         txtOrgNameR306(0).Text = gUser.ORG_NAME
                 
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR306(0).Enabled = False
            txtOrgNameR306(0).Enabled = False
            cmdOrg306(0).Enabled = False
            
            mskOrgCodeR306(1).Text = Format_Org(gUser.ORG_FULLCODE)
            mskOrgCodeR306(1).tag = gUser.ORG_ID
            txtOrgNameR306(1).Text = gUser.ORG_NAME
            mskOrgCodeR306(1).Enabled = False
            txtOrgNameR306(1).Enabled = False
            cmdOrg306(1).Enabled = False
            
            mskDate(6).SetFocus
        
         Else
            mskOrgCodeR306(1).Text = gConstOrgFormat
            mskOrgCodeR306(1).tag = ""
            txtOrgNameR306(1).Text = ""
            mskOrgCodeR306(0).SetFocus
         End If
         
         cboStatus306.listindex = 2
         cboReqType.listindex = 2
         
      Case "ACCR307"
         fraCondition.Visible = True
         frmACCR328.Visible = True
         Call SetPostion(frmACCR328)
         mLock.UnlockUI
         Label71.Caption = "วันที่จัดทำเช็ค/วันที่โอนเงิน"
         mskOrgCodeR328.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR328.tag = gUser.ORG_ID
         txtOrgNameR328.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
             mskOrgCodeR328.Enabled = False
             txtOrgNameR328.Enabled = False
             cmdOrgR328.Enabled = False
             mskDate(0).SetFocus
         Else: mskOrgCodeR328.SetFocus
         End If
         
      Case "ACCR308"
         fraCondition.Visible = True
         frmACCR308.Visible = True
         Call SetPostion(frmACCR308)
         mLock.UnlockUI
         mskOrgCodeR308.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR308.tag = gUser.ORG_ID
         txtOrgNameR308.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR308.Enabled = False
            txtOrgNameR308.Enabled = False
            Command9.Enabled = False
            mskDate(11).SetFocus
            Else: mskOrgCodeR308.SetFocus
         End If
         cboRequestType.listindex = 2
         
      Case "ACCR309"
         fraCondition.Visible = True
         frmACCR309.Visible = True
         Call SetPostion(frmACCR309)
         mLock.UnlockUI
         mskOrgCodeR309.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR309.tag = gUser.ORG_ID
         txtOrgNameR309.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR309.Enabled = False
            txtOrgNameR309.Enabled = False
            Command10.Enabled = False
            txtYearAccr309.SetFocus
            Else: mskOrgCodeR309.SetFocus
         End If

         cboBankType(INDEX_BOOK_BANK_TYPE_R309).listindex = -1
         If mCurent_key_Report = "ACCR309" Then
            cboBankType(INDEX_BOOK_BANK_TYPE_R309).Visible = True
            lblBankType(INDEX_BOOK_BANK_TYPE_R309).Visible = True
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R309), gUser.ORG_CENTER)
         Else
            cboBankType(INDEX_BOOK_BANK_TYPE_R309).Visible = False
            lblBankType(INDEX_BOOK_BANK_TYPE_R309).Visible = False
         End If

      Case "ACCR310"
         fraCondition.Visible = True
         frmACCR310.Visible = True
         lblBgYear310.Caption = "ปีงบประมาณ"
         labDateR310.ForeColor = &HFF0000
         Call SetPostion(frmACCR310)
         mLock.UnlockUI
         mskOrgCodeR310.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR310.tag = gUser.ORG_ID
         txtOrgNameR310.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR310.Enabled = False
            txtOrgNameR310.Enabled = False
            Command11.Enabled = False
            txtYearAccr310.SetFocus
         Else
            mskOrgCodeR310.SetFocus
         End If
                  
      Case "ACCR311", "ACCR322"
         fraCondition.Visible = True
         frmACCR312.Visible = True
         labDateCondition.Caption = "วันที่สัญญา"
         Call SetPostion(frmACCR312)
         mskOrgCodeR312.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR312.tag = gUser.ORG_ID
         txtOrgNameR312.Text = gUser.ORG_NAME
         
         mLock.UnlockUI
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR312.Enabled = False
            txtOrgNameR312.Enabled = False
            Command13.Enabled = False
            mskDate(18).SetFocus
         Else
            If mskOrgCodeR312.Visible And mskOrgCodeR312.Enabled Then
               mskOrgCodeR312.SetFocus
            End If
         End If
         
      Case "ACCR312", "ACCR321"
         fraCondition.Visible = True
         frmACCR312.Visible = True
         labDateCondition.Caption = "วันที่บันทึกรายการ"
         
         Call SetPostion(frmACCR312)
         mLock.UnlockUI
         mskOrgCodeR312.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR312.tag = gUser.ORG_ID
         txtOrgNameR312.Text = gUser.ORG_NAME
         
         mLock.UnlockUI
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR312.Enabled = False
            txtOrgNameR312.Enabled = False
            Command13.Enabled = False
            mskDate(18).SetFocus
         Else
            If mskOrgCodeR312.Visible And mskOrgCodeR312.Enabled Then
               mskOrgCodeR312.SetFocus
            End If
         End If
         
      Case "ACCR313"
         fraCondition.Visible = True
         frmACCR313.Visible = True
         Call SetPostion(frmACCR313)
         mLock.UnlockUI
         mskOrgCodeR313.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR313.tag = gUser.ORG_ID
         txtOrgNameR313.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR313.Enabled = False
            txtOrgNameR313.Enabled = False
            Command14.Enabled = False
            mskDate(20).SetFocus
         Else: mskOrgCodeR313.SetFocus
         End If
         
      Case "ACCR314"
        fraCondition.Visible = True
         frmACCR307.Visible = True
         Call SetPostion(frmACCR307)
         mLock.UnlockUI
         Label95.Caption = "วันที่ตรวจนับเงิน"
         Label97.ForeColor = &HFF0000
         lblR329.Visible = False
         cboSrhType.Visible = False
         mskOrgCodeR307.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR307.tag = gUser.ORG_ID
         txtOrgNameR307.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR307.Enabled = False
            txtOrgNameR307.Enabled = False
            Command8.Enabled = False
            mskDate(9).SetFocus
         Else: mskOrgCodeR307.SetFocus
         End If
         
      Case "ACCR315"
         fraCondition.Visible = True
         frmACCR302.Visible = True
         Call SetPostion(frmACCR302)
         mLock.UnlockUI
         Label73.Caption = "ปีภาษี"
         Label74.Caption = "เดือนภาษี"
         mskOrgCodeR302.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR302.tag = gUser.ORG_ID
         txtOrgNameR302.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR302.Enabled = False
            txtOrgNameR302.Enabled = False
            cmdOrgR302.Enabled = False
            cboMonthAccr302.SetFocus
         Else: mskOrgCodeR302.SetFocus
         End If
         
      Case "ACCR316"
         fraCondition.Visible = True
         frmACCR316.Visible = True
         Call SetPostion(frmACCR316)
         mLock.UnlockUI
         mskOrgCodeR316.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR316.tag = gUser.ORG_ID
         txtOrgNameR316.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR316.Enabled = False
            txtOrgNameR316.Enabled = False
            Command17.Enabled = False
            txtYearAccr316.SetFocus
         Else: mskOrgCodeR316.SetFocus
         End If

         cboBankType(INDEX_BOOK_BANK_TYPE_R316).listindex = -1
         If mCurent_key_Report = "ACCR316" Then
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R316), gUser.ORG_CENTER)
            cboBankType(INDEX_BOOK_BANK_TYPE_R316).Visible = True
            lblBankType(INDEX_BOOK_BANK_TYPE_R316).Visible = True
         Else
            cboBankType(INDEX_BOOK_BANK_TYPE_R316).Visible = False
            lblBankType(INDEX_BOOK_BANK_TYPE_R316).Visible = False
         End If

      Case "ACCR317"
         fraCondition.Visible = True
         frmACCR317.Visible = True
         Call SetPostion(frmACCR317)
         mLock.UnlockUI
         mskOrgCodeR317.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR317.tag = gUser.ORG_ID
         txtOrgNameR317.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR317.Enabled = False
            txtOrgNameR317.Enabled = False
            Command18.Enabled = False
            txtYearAccr317.SetFocus
         Else: mskOrgCodeR317.SetFocus
         End If
       
      Case "ACCR318"
         fraCondition.Visible = True
         frmACCR318.Visible = True
         Call SetPostion(frmACCR318)
         mLock.UnlockUI
         mskOrgCodeR318.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR318.tag = gUser.ORG_ID
         txtOrgNameR318.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR318.Enabled = False
            txtOrgNameR318.Enabled = False
            Command19.Enabled = False
            txtYearAccr318.SetFocus
         Else: mskOrgCodeR318.SetFocus
         End If
         
      Case "ACCR319"
         fraCondition.Visible = True
         frmACCR319.Visible = True
         Call SetPostion(frmACCR319)
         mLock.UnlockUI
         mskOrgCodeR320.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR320.tag = gUser.ORG_ID
         txtOrgNameR320.Text = gUser.ORG_NAME
         txtYearAccr320.SetFocus
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR320.Enabled = False
            txtOrgNameR320.Enabled = False
            Command21.Enabled = False
         End If
         
         Call LstOfficerComboSelect(cboBorrowName, gUser.ORG_ID)
         
      Case "ACCR320"
         fraCondition.Visible = True
         frmACCR307.Visible = True
         Call SetPostion(frmACCR307)
         mLock.UnlockUI
         Label95.Caption = "สิ้นสุด ณ วันที่"
         Label97.ForeColor = &H80000012
         lblR329.Visible = False
         cboSrhType.Visible = False
         mskOrgCodeR307.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR307.tag = gUser.ORG_ID
         txtOrgNameR307.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR307.Enabled = False
            txtOrgNameR307.Enabled = False
            Command8.Enabled = False
            mskDate(9).SetFocus
         Else: mskOrgCodeR307.SetFocus
         End If
         
      Case "ACCR323"
         fraCondition.Visible = True
         frmACCR311.Visible = True
         Call SetPostion(frmACCR311)
         mLock.UnlockUI
         mskOrgCodeR311.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR311.tag = gUser.ORG_ID
         txtOrgNameR311.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR311.Enabled = False
            txtOrgNameR311.Enabled = False
            Command12.Enabled = False
            mskDate(16).SetFocus
         Else: mskOrgCodeR311.SetFocus
         End If
     
     Call LstOfficerComboSelect(cboOfficerName, gUser.ORG_ID)
     
      Case "ACCR324"
'         fraCondition.Visible = True
'         frmACCR302.Visible = True
'         Call SetPostion(frmACCR302)
'         mLock.UnlockUI
'         Label74.ForeColor = &H80000008
'         mskOrgCodeR302.Text = Format_Org(gUser.ORG_FULLCODE)
'         mskOrgCodeR302.tag = gUser.ORG_ID
'         txtOrgNameR302.Text = gUser.ORG_NAME
'         If gUser.ORG_CENTER <> "Y" Then
'            mskOrgCodeR302.Enabled = False
'            txtOrgNameR302.Enabled = False
'            cmdOrgR302.Enabled = False
'            cboYearAccr302.SetFocus
'         Else: mskOrgCodeR302.SetFocus
'         End If
'
'         If gUser.ORG_CENTER <> "Y" Then
'            mskOrgCodeR302.Enabled = False
'            txtOrgNameR302.Enabled = False
'            cmdOrgR302.Enabled = False
'         End If
         fraCondition.Visible = True
         frmACCR310.Visible = True
         lblBgYear310.Caption = "ปีงบประมาณ"
         labDateR310.ForeColor = &HFF0000
         Call SetPostion(frmACCR310)
         mLock.UnlockUI
         mskOrgCodeR310.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR310.tag = gUser.ORG_ID
         txtOrgNameR310.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR310.Enabled = False
            txtOrgNameR310.Enabled = False
            Command11.Enabled = False
            txtYearAccr310.SetFocus
         Else
            mskOrgCodeR310.SetFocus
         End If
'
      Case "ACCR325"
         fraCondition.Visible = True
         frmACCR310.Visible = True
         lblBgYear310.Caption = "ปีภาษี"
         labDateR310.ForeColor = &H0&
         Call SetPostion(frmACCR310)
         mLock.UnlockUI
         mskOrgCodeR310.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR310.tag = gUser.ORG_ID
         txtOrgNameR310.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
            mskOrgCodeR310.Enabled = False
            txtOrgNameR310.Enabled = False
            Command11.Enabled = False
            txtYearAccr310.SetFocus
         Else: mskOrgCodeR310.SetFocus
         End If
         
      Case "ACCR327"
         fraCondition.Visible = True
         usrRptACCR327.Visible = True
            
         usrRptACCR327.Top = 250
         usrRptACCR327.Left = 70
         usrRptACCR327.Width = 5775
         
         Set usrRptACCR327.gClsLockUI = mLock
         
         mLock.UnlockUI
         usrRptACCR327.P_ORG_ID = gUser.ORG_ID
         usrRptACCR327.P_ORG_CODE = gUser.ORG_FULLCODE
         usrRptACCR327.P_ORG_NAME = gUser.ORG_NAME
         usrRptACCR327.P_BUDGET_YEAR = gUser.Default_Budget_Year
         usrRptACCR327.P_DATE_FR = gConstMskDate
         usrRptACCR327.P_DATE_TO = gConstMskDate
         usrRptACCR327.P_CBO_INDEX = 0
            
   Case "ACCR328"
         fraCondition.Visible = True
         frmACCR328.Visible = True
         Call SetPostion(frmACCR328)
         mLock.UnlockUI
          Label71.Caption = "วันที่จัดทำเช็ค"
         mskOrgCodeR328.Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR328.tag = gUser.ORG_ID
         txtOrgNameR328.Text = gUser.ORG_NAME
         If gUser.ORG_CENTER <> "Y" Then
             mskOrgCodeR328.Enabled = False
             txtOrgNameR328.Enabled = False
             cmdOrgR328.Enabled = False
             mskDate(0).SetFocus
         Else: mskOrgCodeR328.SetFocus
         End If
     
Case "ACCR329"
     fraCondition.Visible = True
     frmACCR307.Visible = True
     Call SetPostion(frmACCR307)
     mLock.UnlockUI
     Label95.Caption = "ประจำวันที่"
     Label97.ForeColor = &HFF0000
     lblR329.Visible = True
     cboSrhType.Visible = True
     cboSrhType.listindex = 0
     mskOrgCodeR307.Text = Format_Org(gUser.ORG_FULLCODE)
     mskOrgCodeR307.tag = gUser.ORG_ID
     txtOrgNameR307.Text = gUser.ORG_NAME
     If gUser.ORG_CENTER <> "Y" Then
         mskOrgCodeR307.Enabled = False
         txtOrgNameR307.Enabled = False
         Command8.Enabled = False
         mskDate(9).SetFocus
      Else: mskOrgCodeR307.SetFocus
      End If
      
   End Select
   If fraCondition.Visible = True Then
      FlagSelectRpt = True
      chkToFile.Enabled = True
      chkToFile.value = CHK_FALSE
      txtToFile.Text = ""
   End If
   
   lblReport.Caption = treeReport.SelectedItem.Text & Space(1) & "(" & mCurent_key_Report & ")" 'treeReport.SelectedItem.Key & ")"
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreenReportClick")
   Err.Raise gErrhandler.LastErrNo, "TreenReportClick", gErrhandler.LastErrMsg
End Sub

Private Function ProcessReport() As Boolean
   On Error GoTo ErrHandle
   Dim i            As Long
   Dim ORG_ID       As Long
   Dim Accr302month As String
   Dim Accr304month As String
   Dim Accr315month As String
   Dim sBankType As String
'   Dim Accr324Month As String
   ProcessReport = False
   Load frmPreview

   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
         '************************  EMSF101  ******************************************
      Case "EMSF101"

         '************************  ACCF301  ******************************************
      Case "ACCF301"
         Set rpt = New clsRptACCF301
         Call rpt.AddParam(mskOrgF301.tag, "ORG_ID")
         Call rpt.AddParam(Trim$(txtReqNoF301.Text), "FROM_REQ_NO")
         Call rpt.AddParam(Trim$(txtReqNo_To.Text), "TO_REQ_NO")
   
      Case "ACCF302"
         Set rpt = New clsRptACCF302
         Call rpt.AddParam("2", "SRH_OPTION")
         Call rpt.AddParam("", "REQ_ID")
         Call rpt.AddParam(mskOrgF301.tag, "ORG_ID")
         Call rpt.AddParam(Trim$(txtReqNoF301.Text), "FROM_REQ_NO")
         Call rpt.AddParam(Trim$(txtReqNo_To.Text), "TO_REQ_NO")
         Call rpt.AddParam("Y", "PRINT_COPY_ONLY")
      
         '************************  EMSR101  ******************************************
         
      Case "ACCR301"
         Set rpt = New clsRptACCR301
         Call rpt.AddParam(mskOrgCodeR312.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR312.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(18).Text, "FROM_REQ_DATE")
         Call rpt.AddParam(mskDate(19).Text, "TO_REQ_DATE")
         
      Case "ACCR302", "ACCR326"
         If mCurent_key_Report = "ACCR302" Then
            Set rpt = New clsRptACCR302
         Else
            Set rpt = New clsRptACCR326
         End If
         
         Call GetIndexOfCboMonth(cboMonthAccr302, Accr302month)
         Call rpt.AddParam(mskOrgCodeR302.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR302.Text, "ORG_NAME")
         Call rpt.AddParam(cboYearAccr302.Text, "BUDGET_YEAR")
         Call rpt.AddParam(Accr302month, "MONTH")
         
         
      Case "ACCR303"
         Set rpt = New clsRptACCR303
         Call rpt.AddParam(mskOrgCodeR303.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR303.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(2).Text, "CHEQUE_DATE_FR")
         Call rpt.AddParam(mskDate(29).Text, "CHEQUE_DATE_TO")
         Call rpt.AddParam(cboBookBankR303.Text, "BOOK_BANK_NAME")
         Call rpt.AddParam(marrBookBank(cboBookBankR303.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID), "BOOK_BANK_ID")

      Case "ACCR304"
         Set rpt = New clsRptACCR304
         Call rpt.AddParam(mskOrgCodeR304.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR304.Text, "ORG_NAME")
         Call rpt.AddParam(txtYearAccr304.Text, "YEAR")
         Call GetIndexOfCboMonth(cboMonthAccr304, Accr304month)
         Call rpt.AddParam(Accr304month, "MONTH")
         Call rpt.AddParam(cboBookBankR304.Text, "BOOK_BANK_NAME")
         Call rpt.AddParam(marrBookBank(cboBookBankR304.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID), "BOOK_BANK_ID")
   
      Case "ACCR305"
         Set rpt = New clsRptACCR305
         Call rpt.AddParam(mskOrgCodeR305.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR305.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(4).Text, "FROM_DATE")
         Call rpt.AddParam(mskDate(5).Text, "TO_DATE")
         Call rpt.AddParam(txtReqnoAccr305.Text, "REQ_NO")
         
      Case "ACCR306"
         Set rpt = New clsRptACCR306
         Call rpt.AddParam(mskOrgCodeR306(0).Text, "ORG_CODE_FR")
         Call rpt.AddParam(mskOrgCodeR306(1).Text, "ORG_CODE_TO")
         Call rpt.AddParam(txtOrgNameR306(0).Text, "ORG_NAME_FR")
         Call rpt.AddParam(mskDate(6).Text, "FROM_REQ_DATE")
         Call rpt.AddParam(mskDate(7).Text, "TO_REQ_DATE")
         Call rpt.AddParam(mskDate(8).Text, "FROM_DOC_DATE")
         Call rpt.AddParam(mskDate(3).Text, "TO_DOC_DATE")
         Call rpt.AddParam(txtReqnofromAccr306.Text, "FROM_REQ_NO")
         Call rpt.AddParam(txtReqnotoAccr306.Text, "TO_REQ_NO")
         
         If cboStatus306.Text = "ใช้งาน" Then
            Call rpt.AddParam("Y", "STATUS")
         ElseIf cboStatus306.Text = "ยกเลิก" Then
            Call rpt.AddParam("N", "STATUS")
         Else
            Call rpt.AddParam("", "STATUS")
         End If
         
         If cboReqType.Text = REQUEST_TYPE_1_DESC Then
            Call rpt.AddParam("1", "REQ_TYPE")
         ElseIf cboReqType.Text = REQUEST_TYPE_2_DESC Then
            Call rpt.AddParam("2", "REQ_TYPE")
         Else
            Call rpt.AddParam("", "REQ_TYPE")
         End If
         
         Call rpt.AddParam(cboReqType.Text, "REQ_TYPE_NAME")
         
      Case "ACCR307"
         Set rpt = New clsRptACCR307
            Call rpt.AddParam(mskOrgCodeR328.tag, "ORG_ID")
            Call rpt.AddParam(txtOrgNameR328.Text, "ORG_NAME")
            Call rpt.AddParam(mskDate(0).Text, "CHEQUE_DATE_FR")
            Call rpt.AddParam(mskDate(1).Text, "CHEQUE_DATE_TO")
            Call rpt.AddParam(txtChequeNoFr.Text, "CHEQUE_NO_FR")
            Call rpt.AddParam(txtChequeNoTo.Text, "CHEQUE_NO_TO")
         
      Case "ACCR308"
         Set rpt = New clsRptACCR308
         Call rpt.AddParam(mskOrgCodeR308.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR308.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(11).Text, "FROM_DATE")
         Call rpt.AddParam(mskDate(10).Text, "TO_DATE")
         Call rpt.AddParam(txtReqnofromAccr308.Text, "FROM_REQ_NO")
         Call rpt.AddParam(txtReqnotoAccr308.Text, "TO_REQ_NO")
         Call rpt.AddParam(IIf(cboRequestType.listindex = 2, "", cboRequestType.listindex + 1), "REQ_TYPE")
         Call rpt.AddParam(cboRequestType.Text, "REQ_TYPE_NAME")
         
      Case "ACCR309"
         Set rpt = New clsRptACCR309
         Call rpt.AddParam(mskOrgCodeR309.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR309.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(12).Text, "FROM_DATE")
         Call rpt.AddParam(mskDate(13).Text, "TO_DATE")
         Call rpt.AddParam(txtChNoFromAccr309.Text, "FROM_CHEQUE_NO")
         Call rpt.AddParam(txtChNoToAccr309.Text, "TO_CHEQUE_NO")
         Call rpt.AddParam(txtYearAccr309.Text, "BUDGET_YEAR")

         sBankType = GetBankTypeCode(cboBankType(INDEX_BOOK_BANK_TYPE_R309))
         Call rpt.AddParam(cboBankType(INDEX_BOOK_BANK_TYPE_R309).Text, "BOOK_BANK_TYPE_NAME")
         Call rpt.AddParam(sBankType, "BOOK_BANK_TYPE")

      Case "ACCR310"
         Set rpt = New clsRptACCR310
         Call rpt.AddParam(mskOrgCodeR310.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR310.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(14).Text, "FROM_DATE")
         Call rpt.AddParam(mskDate(15).Text, "TO_DATE")
         Call rpt.AddParam(txtYearAccr310.Text, "BUDGET_YEAR")
         
      Case "ACCR311"
         Set rpt = New clsRptACCR311
         '         Call rpt.AddParam(mskOrgCodeR311.tag, "ORG_ID")
         '         Call rpt.AddParam(txtOrgNameR311.Text, "ORG_NAME")
         '         Call rpt.AddParam(mskDate(16).Text, "FROM_DOC_DATE")
         '         Call rpt.AddParam(mskDate(17).Text, "TO_DOC_DATE")
         
         Call rpt.AddParam(mskOrgCodeR312.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR312.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(18).Text, "FROM_DOC_DATE")
         Call rpt.AddParam(mskDate(19).Text, "TO_DOC_DATE")
         
      Case "ACCR312"
         Set rpt = New clsRptACCR312
         Call rpt.AddParam(mskOrgCodeR312.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR312.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(18).Text, "FROM_DOC_DATE")
         Call rpt.AddParam(mskDate(19).Text, "TO_DOC_DATE")
         
      Case "ACCR313"
         Set rpt = New clsRptACCR313
         Call rpt.AddParam(mskOrgCodeR313.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR313.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(20).Text, "FROM_DATE")
         Call rpt.AddParam(mskDate(21).Text, "TO_DATE")
         Call rpt.AddParam(txtYearAccr313.Text, "BUDGET_YEAR")
         
      Case "ACCR314"
         Set rpt = New clsRptACCR314
         Call rpt.AddParam(mskOrgCodeR307.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR307.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(9).Text, "CHECK_DATE")
         
      Case "ACCR315"
         Set rpt = New clsRptACCR315
         Call rpt.AddParam(mskOrgCodeR302.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR302.Text, "ORG_NAME")
         Call rpt.AddParam(cboYearAccr302.Text, "YYYY")
         Call GetIndexOfCboMonth(cboMonthAccr302, Accr315month)
         Call rpt.AddParam(Accr315month, "MM")
         
      Case "ACCR316"
         Set rpt = New clsRptACCR316
         Call rpt.AddParam(mskOrgCodeR316.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR316.Text, "ORG_NAME")
         Call rpt.AddParam(txtYearAccr316.Text, "BUDGET_YEAR")
         Call rpt.AddParam(txtNoreqAccr316.Text, "JOURNAL_NO")
         Call rpt.AddParam(mskDate(23).Text, "JOURNAL_DATE")
         Call rpt.AddParam(mskDate(17).Text, "JOURNAL_DATE_TO")

         sBankType = GetBankTypeCode(cboBankType(INDEX_BOOK_BANK_TYPE_R316))
         Call rpt.AddParam(cboBankType(INDEX_BOOK_BANK_TYPE_R316).Text, "BOOK_BANK_TYPE_NAME")
         Call rpt.AddParam(sBankType, "BOOK_BANK_TYPE")

      Case "ACCR317"
         Set rpt = New clsRptACCR317
         Call rpt.AddParam(mskOrgCodeR317.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR317.Text, "ORG_NAME")
         Call rpt.AddParam(txtYearAccr317.Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskDate(24).Text, "JOURNAL_DATE")
         Call rpt.AddParam(mskDate(26).Text, "JOURNAL_DATE_TO")

      Case "ACCR318"
         Set rpt = New clsRptACCR318
         Call rpt.AddParam(mskOrgCodeR318.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR318.Text, "ORG_NAME")
         Call rpt.AddParam(txtYearAccr318.Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskDate(25).Text, "JOURNAL_DATE")
         Call rpt.AddParam(mskDate(27).Text, "JOURNAL_DATE_TO")
         
      Case "ACCR319"
         Set rpt = New clsRptACCR319
         Call rpt.AddParam(mskOrgCodeR320.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR320.Text, "ORG_NAME")
         Call rpt.AddParam(txtYearAccr320.Text, "BUDGET_YEAR")
         Call rpt.AddParam(cboBorrowName.Text, "BORROW_NAME")
         Call rpt.AddParam(UnFormat_CardID(txtCardIdAccr320.Text), "CARD_ID")
         If mskDocNoAccr320.Text <> gConstBorrowDocNo Then
            Call rpt.AddParam(mskDocNoAccr320.Text, "DOC_NO")
         Else
            Call rpt.AddParam("", "DOC_NO")
         End If
         
      Case "ACCR320"
         Set rpt = New clsRptACCR320
         Call rpt.AddParam(mskOrgCodeR307.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR307.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(9).Text, "CON_DATE")
         
      Case "ACCR321"
         Set rpt = New clsRptACCR321
         Call rpt.AddParam(mskOrgCodeR312.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR312.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(18).Text, "FROM_DOC_DATE")
         Call rpt.AddParam(mskDate(19).Text, "TO_DOC_DATE")
         
      Case "ACCR322"
         Set rpt = New clsRptACCR322
         '         Call rpt.AddParam(mskOrgCodeR311.tag, "ORG_ID")
         '         Call rpt.AddParam(mskOrgCodeR311.Text, "ORG_CODE")
         '         Call rpt.AddParam(txtOrgNameR311.Text, "ORG_NAME")
         '         Call rpt.AddParam(mskDate(16).Text, "FROM_DOC_DATE")
         '         Call rpt.AddParam(mskDate(17).Text, "TO_DOC_DATE")
      
         Call rpt.AddParam(mskOrgCodeR312.tag, "ORG_ID")
         Call rpt.AddParam(mskOrgCodeR312.Text, "ORG_CODE")
         Call rpt.AddParam(txtOrgNameR312.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(18).Text, "FROM_DOC_DATE")
         Call rpt.AddParam(mskDate(19).Text, "TO_DOC_DATE")
               
      Case "ACCR323"
         Set rpt = New clsRptACCR323
         Call rpt.AddParam(mskOrgCodeR311.tag, "ORG_ID")
         Call rpt.AddParam(mskOrgCodeR311.Text, "ORG_CODE")
         Call rpt.AddParam(txtOrgNameR311.Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(16).Text, "TRANS_DATE")
         Call rpt.AddParam(cboOfficerName.Text, "OFFICER_NAME")
         Call rpt.AddParam(txtOfficerPos.Text, "OFFICER_POS")
                  
      Case "ACCR324"
         Set rpt = New clsRptACCR324
         Call rpt.AddParam(mskOrgCodeR310.tag, "ORG_ID")
         Call rpt.AddParam(txtOrgNameR310.Text, "ORG_NAME")
         Call rpt.AddParam(txtYearAccr310.Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskDate(14).Text, "FROM_REQ_DATE")
         Call rpt.AddParam(mskDate(15).Text, "TO_REQ_DATE")
         
      Case "ACCR325"
         Set rpt = New clsRptACCR325
         Call rpt.AddParam(mskOrgCodeR310.tag, "ORG_ID")
         Call rpt.AddParam(txtYearAccr310.Text, "YEAR")
         Call rpt.AddParam(mskDate(14).Text, "FROM_DATE")
         Call rpt.AddParam(mskDate(15).Text, "TO_DATE")
                  
      Case "ACCR327"
         Set rpt = New clsRptACCR327
         Call rpt.AddParam(usrRptACCR327.P_BUDGET_YEAR, "BUDGET_YEAR")
         Call rpt.AddParam(usrRptACCR327.P_ORG_ID, "ORG_ID")
         Call rpt.AddParam(usrRptACCR327.P_ORG_CODE, "ORG_CODE")
         Call rpt.AddParam(usrRptACCR327.P_ORG_NAME, "ORG_NAME")
         Call rpt.AddParam(usrRptACCR327.P_DATE_FR, "DATE_FR")
         Call rpt.AddParam(usrRptACCR327.P_DATE_TO, "DATE_TO")
         Call rpt.AddParam(usrRptACCR327.P_REF_TYPE, "SRH_OPTION")
         
   Case "ACCR328"
     Set rpt = New clsRptACCR328
     Call rpt.AddParam(mskOrgCodeR328.tag, "ORG_ID")
     Call rpt.AddParam(txtOrgNameR328.Text, "ORG_NAME")
     Call rpt.AddParam(mskDate(0).Text, "CHEQUE_DATE_FR")
     Call rpt.AddParam(mskDate(1).Text, "CHEQUE_DATE_TO")
     Call rpt.AddParam(txtChequeNoFr.Text, "CHEQUE_NO_FR")
     Call rpt.AddParam(txtChequeNoTo.Text, "CHEQUE_NO_TO")
        
   Case "ACCR329"
     Set rpt = New clsRptACCR329
     Call rpt.AddParam(mskOrgCodeR307.tag, "ORG_ID")
     Call rpt.AddParam(txtOrgNameR307.Text, "ORG_NAME")
     Call rpt.AddParam(mskDate(9).Text, "SRH_DATE")
     If cboSrhType.Text = "รับ" Then
            Call rpt.AddParam("R", "SRH_TYPE")
     ElseIf cboSrhType.Text = "จ่าย" Then
            Call rpt.AddParam("E", "SRH_TYPE")
     Else
            Call rpt.AddParam("", "SRH_TYPE")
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
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปี", " [YYYY ไม่น้อยกว่า 2400]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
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
   On Error GoTo ErrHandle
   Dim i As Integer

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With sForm.cboTax_Date(Index)
      .Clear
      For i = 1 To 12
         .AddItem LongMonthTH(i)
      Next

   End With
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ADDTAX_DATE_REPORT")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub treeReport_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClearField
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

Private Sub init_cboBudgetEquipType(ByVal cbo As ComboBox)
   On Error GoTo ErrHandle
   cbo.Clear
   cbo.AddItem "งานเงินทุนหมุนเวียน"
   cbo.AddItem "งานนอกเงินทุนหมุนเวียน"
   cbo.AddItem "ทั้งหมด"
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init_cboBudgetEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function get_cboBudgetEquipType(ByVal cbo As ComboBox) As String
   On Error GoTo ErrHandle
   Select Case cbo.listindex
      Case 0: get_cboBudgetEquipType = gBudgetEquipType.NonGov_Code
      Case 1: get_cboBudgetEquipType = gBudgetEquipType.Gov_Code
      Case 2: get_cboBudgetEquipType = ""
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "get_cboBudgetEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function get_cboBudgetEquipTypeDesc(ByVal cbo As ComboBox) As String
   On Error GoTo ErrHandle
   Select Case cbo.listindex
      Case 0: get_cboBudgetEquipTypeDesc = gBudgetEquipType.NonGov_Desc
      Case 1: get_cboBudgetEquipTypeDesc = gBudgetEquipType.Gov_Desc
      Case 2: get_cboBudgetEquipTypeDesc = "ทั้งหมด"
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "get_cboBudgetEquipTypeDesc")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub set_cboBudgetEquipType(ByVal cbo As ComboBox, ByVal BudgetEquipType As String)
   On Error GoTo ErrHandle
   Select Case BudgetEquipType
      Case "F"
         cbo.listindex = 0
      Case "B"
         cbo.listindex = 1
      Case Else
         cbo.listindex = 2
   End Select
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "set_cboBudgetEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function validate_cboBudgetEquipType(ByVal cbo As ComboBox, _
                                             ByVal isRequired As Boolean) As Boolean
   On Error GoTo ErrHandle
   If isRequired Then
      If cbo.listindex < 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         validate_cboBudgetEquipType = False
         Exit Function
      End If
   End If
   validate_cboBudgetEquipType = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validate_cboBudgetEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskOrgCodeR302_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR302) Then GoTo BEFORE_EXIT
   txtOrgNameR302.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR302_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR303_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR303) Then GoTo BEFORE_EXIT
   txtOrgNameR303.Text = cOrg.ORG_NAME
   
   Call LoadCboBookBank(cboBookBankR303, marrBookBank, "", cOrg.ORG_ID)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR303_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR304_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR304) Then GoTo BEFORE_EXIT
   txtOrgNameR304.Text = cOrg.ORG_NAME
   Call LoadCboBookBank(cboBookBankR304, marrBookBank, "", cOrg.ORG_ID)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR304_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR305_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR305) Then GoTo BEFORE_EXIT
   txtOrgNameR305.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR305_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR307_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR307) Then GoTo BEFORE_EXIT
   txtOrgNameR307.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR307_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR308_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR308) Then GoTo BEFORE_EXIT
   txtOrgNameR308.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR308_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR309_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR309) Then GoTo BEFORE_EXIT
   txtOrgNameR309.Text = cOrg.ORG_NAME
   
   Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R309), cOrg.ORG_CENTER)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR309_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR310_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR310) Then GoTo BEFORE_EXIT
   txtOrgNameR310.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR310_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR302_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR302.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR302_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR303_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR303.Text = ""
   cboBookBankR303.Clear
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR303_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR304_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR304.Text = ""
   cboBookBankR304.Clear
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR304_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR305_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR305.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR305_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR307_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR307.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR307_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR308_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR308.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR308_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR309_Change()
   On Error GoTo ErrHandle

   txtOrgNameR309.Text = ""
   cboBankType(INDEX_BOOK_BANK_TYPE_R309).Clear

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR309_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR310_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR310.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR310_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR311_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR311) Then GoTo BEFORE_EXIT
   txtOrgNameR311.Text = cOrg.ORG_NAME
   
   Call LstOfficerComboSelect(cboOfficerName, cOrg.ORG_ID)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR311_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR311_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR311.Text = ""
   cboOfficerName.Clear
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR311_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR312_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR312) Then GoTo BEFORE_EXIT
   txtOrgNameR312.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR312_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR312_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR312.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR312_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR313_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR313) Then GoTo BEFORE_EXIT
   txtOrgNameR313.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR313_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR313_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR313.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR313_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskOrgCodeR316_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR316) Then GoTo BEFORE_EXIT
   txtOrgNameR316.Text = cOrg.ORG_NAME

   Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R316), cOrg.ORG_CENTER)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR316_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR316_Change()
   On Error GoTo ErrHandle

   txtOrgNameR316.Text = ""
   cboBankType(INDEX_BOOK_BANK_TYPE_R316).Clear

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR316_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR317_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR317) Then GoTo BEFORE_EXIT
   txtOrgNameR317.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR317_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR317_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR317.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR317_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR318_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR318) Then GoTo BEFORE_EXIT
   txtOrgNameR318.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR318_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR318_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR318.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR318_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR320_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgCodeR320) Then GoTo BEFORE_EXIT
   txtOrgNameR320.Text = cOrg.ORG_NAME
   Call LstOfficerComboSelect(cboBorrowName, cOrg.ORG_ID)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR320_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR320_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameR320.Text = ""
   cboBorrowName.Clear
   txtCardIdAccr320.Text = gConstCardIDFormat
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR320_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgF301_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cOrg As clsOrg
   Set cOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cOrg, mskOrgF301) Then GoTo BEFORE_EXIT
   txtOrgNameF301.Text = cOrg.ORG_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgF301_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgF301_Change()
   On Error GoTo ErrHandle
   
   txtOrgNameF301.Text = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgF301_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearAll()
   On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is textbox Then
         obj.Text = ""
      End If
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 0
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.name = "mskDate" Then obj.Text = gConstMskDate
      End If
   Next obj
   txtToFile.Locked = True
   cmdToFile.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearAll", gErrhandler.LastErrMsg
End Sub
