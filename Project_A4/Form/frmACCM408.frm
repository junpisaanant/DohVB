VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCM408 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8100
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13275
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8100
   ScaleWidth      =   13275
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   7290
      TabIndex        =   28
      Top             =   6660
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   0
      TabIndex        =   23
      Top             =   6480
      Width           =   5535
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Check1"
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   240
         Width           =   255
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   4800
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1290
         TabIndex        =   25
         Top             =   180
         Width           =   3450
         _ExtentX        =   6085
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
      Begin VB.Label Label60 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "นำลง File :"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   480
         TabIndex        =   27
         Top             =   240
         Width           =   705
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
      TabIndex        =   12
      Top             =   9750
      Width           =   5445
      Begin VB.ComboBox cboBudgetEquipType129 
         Height          =   315
         Left            =   1140
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1110
         Width           =   1995
      End
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   1890
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   390
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   1890
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin EMS.SmartTextBox txtDescOrg129 
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   16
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
         TabIndex        =   17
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
         TabIndex        =   18
         Top             =   7000
         Width           =   500
         _ExtentX        =   873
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
         TabIndex        =   19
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
         TabIndex        =   22
         Top             =   1170
         Width           =   915
      End
      Begin VB.Label Label45 
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน "
         Height          =   195
         Left            =   330
         TabIndex        =   21
         Top             =   420
         Width           =   885
      End
      Begin VB.Label Label44 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   810
         TabIndex        =   20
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
      TabIndex        =   5
      Top             =   9540
      Width           =   5445
      Begin VB.ComboBox cboBudgetEquipType128 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   900
         Width           =   1995
      End
      Begin EMS.SmartTextBox txtEqTypeCode20_From 
         Height          =   315
         Left            =   1920
         TabIndex        =   7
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
         TabIndex        =   8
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
         TabIndex        =   11
         Top             =   960
         Width           =   915
      End
      Begin VB.Label Label821 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   690
         TabIndex        =   10
         Top             =   570
         Width           =   1215
      End
      Begin VB.Label Label43 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2760
         TabIndex        =   9
         Top             =   540
         Width           =   315
      End
   End
   Begin VB.CommandButton cmdEnd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10230
      TabIndex        =   32
      Top             =   6660
      Width           =   1450
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตัวอย่างก่อนพิมพ์"
      Height          =   375
      Left            =   8760
      TabIndex        =   30
      Top             =   6660
      Width           =   1450
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เงื่อนไขการออกรายงาน"
         Height          =   5625
         Left            =   5640
         TabIndex        =   1
         Top             =   780
         Width           =   5955
         Begin VB.Frame fraACCR419 
            BackColor       =   &H00C0FFFF&
            Height          =   2475
            Left            =   210
            TabIndex        =   199
            Top             =   1560
            Width           =   5655
            Begin VB.CommandButton cmdAssetOffEq 
               Caption         =   "..."
               Enabled         =   0   'False
               Height          =   315
               Index           =   0
               Left            =   2250
               Style           =   1  'Graphical
               TabIndex        =   247
               TabStop         =   0   'False
               Top             =   1740
               Width           =   375
            End
            Begin VB.ComboBox cboEqAssetType 
               Height          =   315
               Index           =   0
               ItemData        =   "frmACCM408.frx":0000
               Left            =   3540
               List            =   "frmACCM408.frx":0028
               Style           =   2  'Dropdown List
               TabIndex        =   243
               Top             =   300
               Width           =   1800
            End
            Begin EMS.SmartTextBox txtEqTypeName 
               Height          =   315
               Index           =   1
               Left            =   2730
               TabIndex        =   215
               TabStop         =   0   'False
               Top             =   1380
               Width           =   2700
               _ExtentX        =   4763
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Index           =   1
               Left            =   1560
               TabIndex        =   211
               Top             =   1380
               Width           =   735
               _ExtentX        =   1296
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
            Begin VB.ComboBox cboBudgetMonth 
               Height          =   315
               Index           =   0
               Left            =   1560
               Style           =   2  'Dropdown List
               TabIndex        =   203
               Top             =   660
               Width           =   1485
            End
            Begin VB.CommandButton cmdEqType 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   2330
               TabIndex        =   202
               Top             =   1020
               Width           =   375
            End
            Begin VB.CommandButton cmdEqType 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   2330
               TabIndex        =   201
               Top             =   1380
               Width           =   375
            End
            Begin VB.ComboBox cboBudgetMonth 
               Height          =   315
               Index           =   1
               Left            =   3540
               Style           =   2  'Dropdown List
               TabIndex        =   200
               Top             =   660
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   0
               Left            =   1560
               TabIndex        =   205
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtEqTypeCode 
               Height          =   315
               Index           =   0
               Left            =   1560
               TabIndex        =   204
               Top             =   1020
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtEqTypeName 
               Height          =   315
               Index           =   0
               Left            =   2730
               TabIndex        =   212
               TabStop         =   0   'False
               Top             =   1020
               Width           =   2700
               _ExtentX        =   4763
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtAssetOffEqCode 
               Height          =   315
               Index           =   0
               Left            =   1560
               TabIndex        =   248
               Top             =   1740
               Width           =   660
               _ExtentX        =   1164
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
            Begin EMS.SmartTextBox txtAssetOffEqName 
               Height          =   315
               Index           =   0
               Left            =   2650
               TabIndex        =   249
               TabStop         =   0   'False
               Top             =   1740
               Width           =   2780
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
            Begin VB.Label lblAssetOffEq 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสครุภัณฑ์"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   645
               TabIndex        =   250
               Top             =   1800
               Width           =   840
            End
            Begin VB.Label lblR419 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภท"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   5
               Left            =   2940
               TabIndex        =   244
               Top             =   360
               Width           =   555
            End
            Begin VB.Label lblR419 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   4
               Left            =   1305
               TabIndex        =   217
               Top             =   1440
               Width           =   180
            End
            Begin VB.Label lblR419 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทครุภัณฑ์"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   3
               Left            =   105
               TabIndex        =   216
               Top             =   1080
               Width           =   1395
            End
            Begin VB.Label lblR419 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   2
               Left            =   3285
               TabIndex        =   208
               Top             =   720
               Width           =   180
            End
            Begin VB.Label lblR419 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   1095
               TabIndex        =   207
               Top             =   720
               Width           =   390
            End
            Begin VB.Label lblR419 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   0
               Left            =   645
               TabIndex        =   206
               Top             =   360
               Width           =   870
            End
         End
         Begin VB.Frame fraACCR420 
            BackColor       =   &H00C0FFFF&
            Height          =   3675
            Left            =   90
            TabIndex        =   219
            Top             =   1410
            Width           =   5655
            Begin VB.CommandButton cmdAssetOffEq 
               Caption         =   "..."
               Enabled         =   0   'False
               Height          =   315
               Index           =   1
               Left            =   2230
               Style           =   1  'Graphical
               TabIndex        =   251
               TabStop         =   0   'False
               Top             =   2820
               Width           =   375
            End
            Begin VB.ComboBox cboEqAssetType 
               Height          =   315
               Index           =   1
               ItemData        =   "frmACCM408.frx":009A
               Left            =   3540
               List            =   "frmACCM408.frx":00C2
               Style           =   2  'Dropdown List
               TabIndex        =   245
               Top             =   300
               Width           =   1800
            End
            Begin EMS.SmartTextBox txtEqNo 
               Height          =   315
               Left            =   1560
               TabIndex        =   241
               Top             =   2460
               Width           =   2040
               _ExtentX        =   3598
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
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   13
               Left            =   4680
               Style           =   1  'Graphical
               TabIndex        =   237
               Top             =   2100
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   12
               Left            =   2730
               Style           =   1  'Graphical
               TabIndex        =   236
               Top             =   2100
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   11
               Left            =   4680
               Style           =   1  'Graphical
               TabIndex        =   231
               Top             =   1740
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   10
               Left            =   2730
               Style           =   1  'Graphical
               TabIndex        =   230
               Top             =   1740
               Width           =   375
            End
            Begin EMS.SmartTextBox txtEqTypeCode 
               Height          =   315
               Index           =   2
               Left            =   1560
               TabIndex        =   209
               Top             =   1020
               Width           =   735
               _ExtentX        =   1296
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
            Begin VB.ComboBox cboBudgetMonth 
               Height          =   315
               Index           =   3
               Left            =   3540
               Style           =   2  'Dropdown List
               TabIndex        =   210
               Top             =   660
               Width           =   1485
            End
            Begin VB.CommandButton cmdEqType 
               Caption         =   "..."
               Height          =   315
               Index           =   3
               Left            =   2340
               TabIndex        =   223
               Top             =   1380
               Width           =   375
            End
            Begin VB.CommandButton cmdEqType 
               Caption         =   "..."
               Height          =   315
               Index           =   2
               Left            =   2340
               TabIndex        =   222
               Top             =   1020
               Width           =   375
            End
            Begin VB.ComboBox cboBudgetMonth 
               Height          =   315
               Index           =   2
               Left            =   1560
               Style           =   2  'Dropdown List
               TabIndex        =   221
               Top             =   660
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   1
               Left            =   1560
               TabIndex        =   213
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtEqTypeCode 
               Height          =   315
               Index           =   3
               Left            =   1560
               TabIndex        =   214
               Top             =   1380
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
               Index           =   2
               Left            =   2760
               TabIndex        =   218
               TabStop         =   0   'False
               Top             =   1020
               Width           =   2700
               _ExtentX        =   4763
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Index           =   3
               Left            =   2760
               TabIndex        =   220
               TabStop         =   0   'False
               Top             =   1380
               Width           =   2700
               _ExtentX        =   4763
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Height          =   315
               Index           =   10
               Left            =   1560
               TabIndex        =   229
               Top             =   1740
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
               Index           =   11
               Left            =   3510
               TabIndex        =   232
               Top             =   1740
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
               Index           =   12
               Left            =   1560
               TabIndex        =   235
               Top             =   2100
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
               Index           =   13
               Left            =   3510
               TabIndex        =   238
               Top             =   2100
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtAssetOffEqCode 
               Height          =   315
               Index           =   1
               Left            =   1560
               TabIndex        =   252
               Top             =   2820
               Width           =   660
               _ExtentX        =   1164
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
            Begin EMS.SmartTextBox txtAssetOffEqName 
               Height          =   315
               Index           =   1
               Left            =   2640
               TabIndex        =   253
               TabStop         =   0   'False
               Top             =   2820
               Width           =   2780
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
            Begin VB.Label lblAssetOffEq 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสครุภัณฑ์"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   630
               TabIndex        =   254
               Top             =   2880
               Width           =   840
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภท"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   10
               Left            =   2940
               TabIndex        =   246
               Top             =   360
               Width           =   555
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขครุภัณฑ์"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   9
               Left            =   270
               TabIndex        =   242
               Top             =   2520
               Width           =   1200
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   8
               Left            =   3240
               TabIndex        =   240
               Top             =   2160
               Width           =   180
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่จำหน่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   7
               Left            =   630
               TabIndex        =   239
               Top             =   2160
               Width           =   885
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   6
               Left            =   3240
               TabIndex        =   234
               Top             =   1800
               Width           =   180
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ตรวจรับ"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   5
               Left            =   630
               TabIndex        =   233
               Top             =   1800
               Width           =   885
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   4
               Left            =   1305
               TabIndex        =   228
               Top             =   1440
               Width           =   180
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทครุภัณฑ์"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   3
               Left            =   105
               TabIndex        =   227
               Top             =   1080
               Width           =   1395
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   2
               Left            =   3285
               TabIndex        =   226
               Top             =   720
               Width           =   180
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   1095
               TabIndex        =   225
               Top             =   720
               Width           =   390
            End
            Begin VB.Label lblR420 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   0
               Left            =   645
               TabIndex        =   224
               Top             =   360
               Width           =   870
            End
         End
         Begin VB.Frame fraACCR402 
            BackColor       =   &H00C0FFFF&
            Height          =   3735
            Left            =   180
            TabIndex        =   44
            Top             =   1680
            Width           =   5655
            Begin EMS.SmartTextBox txtMechName 
               Height          =   315
               Index           =   5
               Left            =   3195
               TabIndex        =   185
               TabStop         =   0   'False
               Top             =   2130
               Width           =   2280
               _ExtentX        =   4022
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.CommandButton cmdMech 
               Caption         =   "..."
               Height          =   315
               Index           =   5
               Left            =   2760
               TabIndex        =   184
               TabStop         =   0   'False
               Top             =   2130
               Width           =   375
            End
            Begin VB.CommandButton cmdMech 
               Caption         =   "..."
               Height          =   315
               Index           =   4
               Left            =   2760
               TabIndex        =   178
               TabStop         =   0   'False
               Top             =   1770
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   2
               Left            =   3165
               Style           =   1  'Graphical
               TabIndex        =   69
               Top             =   3240
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   3
               Left            =   5085
               Style           =   1  'Graphical
               TabIndex        =   68
               Top             =   3240
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   0
               Left            =   3165
               Style           =   1  'Graphical
               TabIndex        =   63
               Top             =   2880
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   1
               Left            =   5085
               Style           =   1  'Graphical
               TabIndex        =   62
               Top             =   2880
               Width           =   375
            End
            Begin VB.CommandButton cmdDoh_id 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   3390
               Style           =   1  'Graphical
               TabIndex        =   59
               Top             =   2490
               Width           =   375
            End
            Begin VB.ComboBox cboMonth2R402 
               Height          =   315
               Left            =   4020
               Style           =   2  'Dropdown List
               TabIndex        =   57
               Top             =   660
               Width           =   1485
            End
            Begin VB.ComboBox cboMonthR402 
               Height          =   315
               Left            =   1980
               Style           =   2  'Dropdown List
               TabIndex        =   47
               Top             =   660
               Width           =   1485
            End
            Begin VB.CommandButton cmdOrg 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   2760
               TabIndex        =   46
               TabStop         =   0   'False
               Top             =   1020
               Width           =   375
            End
            Begin VB.CommandButton cmdOrg 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   2760
               TabIndex        =   45
               TabStop         =   0   'False
               Top             =   1380
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   0
               Left            =   3195
               TabIndex        =   48
               TabStop         =   0   'False
               Top             =   1020
               Width           =   2280
               _ExtentX        =   4022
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
            Begin MSMask.MaskEdBox mskOrgID 
               Height          =   315
               Index           =   0
               Left            =   1980
               TabIndex        =   49
               Top             =   1035
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearR402 
               Height          =   315
               Left            =   1980
               TabIndex        =   50
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
               Index           =   1
               Left            =   3195
               TabIndex        =   51
               TabStop         =   0   'False
               Top             =   1380
               Width           =   2280
               _ExtentX        =   4022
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
            Begin MSMask.MaskEdBox mskOrgID 
               Height          =   315
               Index           =   1
               Left            =   1980
               TabIndex        =   52
               Top             =   1395
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDoh_id 
               Height          =   315
               Index           =   0
               Left            =   1980
               TabIndex        =   60
               Top             =   2505
               Width           =   1380
               _ExtentX        =   2434
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   14
               Mask            =   "##-####-##-#"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   0
               Left            =   1980
               TabIndex        =   64
               Top             =   2880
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
               Left            =   3915
               TabIndex        =   65
               Top             =   2880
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
               Index           =   2
               Left            =   1980
               TabIndex        =   70
               Top             =   3240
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
               Index           =   3
               Left            =   3915
               TabIndex        =   71
               Top             =   3240
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtMechName 
               Height          =   315
               Index           =   4
               Left            =   3195
               TabIndex        =   179
               TabStop         =   0   'False
               Top             =   1770
               Width           =   2280
               _ExtentX        =   4022
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin MSMask.MaskEdBox mskMechCode 
               Height          =   315
               Index           =   4
               Left            =   1980
               TabIndex        =   181
               Top             =   1770
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   2
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskMechCode 
               Height          =   315
               Index           =   5
               Left            =   1980
               TabIndex        =   183
               Top             =   2130
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   2
               PromptChar      =   "_"
            End
            Begin VB.Label Label61 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1110
               TabIndex        =   182
               Top             =   2130
               Width           =   825
            End
            Begin VB.Label Label59 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสประเภทเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   150
               TabIndex        =   180
               Top             =   1800
               Width           =   1785
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่จำหน่าย"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   780
               TabIndex        =   73
               Top             =   3270
               Width           =   1080
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   3525
               TabIndex        =   72
               Top             =   3300
               Width           =   270
            End
            Begin VB.Label Label86 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ตรวจรับ"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   780
               TabIndex        =   67
               Top             =   2910
               Width           =   1080
            End
            Begin VB.Label Label84 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   3525
               TabIndex        =   66
               Top             =   2940
               Width           =   270
            End
            Begin VB.Label lblDoh_ID 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หมายเลขเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   330
               TabIndex        =   61
               Top             =   2520
               Width           =   1575
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3480
               TabIndex        =   58
               Top             =   720
               Width           =   375
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ศูนย์เครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   56
               Top             =   1080
               Width           =   1785
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   780
               TabIndex        =   55
               Top             =   720
               Width           =   1095
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   930
               TabIndex        =   54
               Top             =   360
               Width           =   975
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   840
               TabIndex        =   53
               Top             =   1440
               Width           =   1065
            End
         End
         Begin VB.Frame fraACCR407 
            BackColor       =   &H00C0FFFF&
            Height          =   2430
            Left            =   120
            TabIndex        =   138
            Top             =   2880
            Width           =   5655
            Begin VB.ComboBox cboDataGroup 
               Height          =   315
               Index           =   1
               Left            =   1530
               TabIndex        =   192
               Text            =   "cboDataGroup"
               Top             =   1410
               Width           =   1485
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   10
               Left            =   3360
               Style           =   2  'Dropdown List
               TabIndex        =   174
               Top             =   690
               Width           =   1485
            End
            Begin VB.ComboBox cboOffeq 
               Height          =   315
               Index           =   1
               Left            =   1530
               Style           =   2  'Dropdown List
               TabIndex        =   143
               Top             =   1050
               Width           =   3915
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   6
               Left            =   1530
               Style           =   2  'Dropdown List
               TabIndex        =   139
               Top             =   690
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearR407 
               Height          =   315
               Left            =   1530
               TabIndex        =   140
               Top             =   300
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label Label63 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภท"
               Height          =   195
               Left            =   900
               TabIndex        =   191
               Top             =   1470
               Width           =   555
            End
            Begin VB.Label Label57 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3105
               TabIndex        =   175
               Top             =   750
               Width           =   180
            End
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภทครุภัณฑ์"
               Height          =   195
               Left            =   345
               TabIndex        =   144
               Top             =   1110
               Width           =   1110
            End
            Begin VB.Label Label40 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   585
               TabIndex        =   142
               Top             =   360
               Width           =   870
            End
            Begin VB.Label Label39 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1065
               TabIndex        =   141
               Top             =   750
               Width           =   390
            End
         End
         Begin VB.Frame fraACCR404 
            BackColor       =   &H00C0FFFF&
            Height          =   2355
            Left            =   120
            TabIndex        =   107
            Top             =   2040
            Width           =   5655
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   3
               Left            =   3990
               Style           =   2  'Dropdown List
               TabIndex        =   111
               Top             =   780
               Width           =   1485
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   2
               Left            =   1830
               Style           =   2  'Dropdown List
               TabIndex        =   110
               Top             =   780
               Width           =   1485
            End
            Begin VB.ComboBox cboBuildtype 
               Height          =   315
               Index           =   0
               Left            =   1830
               Style           =   2  'Dropdown List
               TabIndex        =   109
               Top             =   1200
               Width           =   3645
            End
            Begin EMS.SmartTextBox txtEq_no_fr_Accr404 
               Height          =   315
               Left            =   1830
               TabIndex        =   108
               Top             =   1590
               Width           =   1485
               _ExtentX        =   2619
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
            Begin EMS.SmartTextBox txtYearR404 
               Height          =   315
               Left            =   1830
               TabIndex        =   112
               Top             =   390
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtEq_no_to_Accr404 
               Height          =   315
               Left            =   4020
               TabIndex        =   113
               Top             =   1590
               Width           =   1485
               _ExtentX        =   2619
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin VB.Label Label33 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   750
               TabIndex        =   119
               Top             =   450
               Width           =   975
            End
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   570
               TabIndex        =   118
               Top             =   840
               Width           =   1125
            End
            Begin VB.Label Label31 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   3390
               TabIndex        =   117
               Top             =   810
               Width           =   270
            End
            Begin VB.Label Label30 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภทครุภัณฑ์"
               Height          =   225
               Left            =   570
               TabIndex        =   116
               Top             =   1230
               Width           =   1155
            End
            Begin VB.Label Label29 
               BackColor       =   &H00C0FFFF&
               Caption         =   "หมายเลขครุภัณฑ์"
               Height          =   255
               Left            =   480
               TabIndex        =   115
               Top             =   1620
               Width           =   1365
            End
            Begin VB.Label Label26 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   3450
               TabIndex        =   114
               Top             =   1650
               Width           =   270
            End
         End
         Begin VB.Frame fraACCR406 
            BackColor       =   &H00C0FFFF&
            Height          =   2415
            Left            =   180
            TabIndex        =   125
            Top             =   3060
            Width           =   5655
            Begin VB.ComboBox cboDataGroup 
               Height          =   315
               Index           =   0
               Left            =   1980
               TabIndex        =   190
               Text            =   "cboDataGroup"
               Top             =   1800
               Width           =   1485
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   9
               Left            =   3930
               Style           =   2  'Dropdown List
               TabIndex        =   172
               Top             =   660
               Width           =   1485
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   5
               Left            =   1980
               Style           =   2  'Dropdown List
               TabIndex        =   128
               Top             =   660
               Width           =   1485
            End
            Begin VB.CommandButton cmdMech 
               Caption         =   "..."
               Height          =   315
               Index           =   2
               Left            =   2760
               TabIndex        =   127
               Top             =   1020
               Width           =   375
            End
            Begin VB.CommandButton cmdMech 
               Caption         =   "..."
               Height          =   315
               Index           =   3
               Left            =   2760
               TabIndex        =   126
               Top             =   1380
               Width           =   375
            End
            Begin EMS.SmartTextBox txtMechName 
               Height          =   315
               Index           =   2
               Left            =   3195
               TabIndex        =   129
               TabStop         =   0   'False
               Top             =   1020
               Width           =   2280
               _ExtentX        =   4022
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
            Begin MSMask.MaskEdBox mskMechCode 
               Height          =   315
               Index           =   2
               Left            =   1980
               TabIndex        =   130
               Top             =   1035
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   2
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearR406 
               Height          =   315
               Left            =   1980
               TabIndex        =   131
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtMechName 
               Height          =   315
               Index           =   3
               Left            =   3195
               TabIndex        =   132
               TabStop         =   0   'False
               Top             =   1380
               Width           =   2280
               _ExtentX        =   4022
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
            Begin MSMask.MaskEdBox mskMechCode 
               Height          =   315
               Index           =   3
               Left            =   1980
               TabIndex        =   133
               Top             =   1395
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   2
               PromptChar      =   "_"
            End
            Begin VB.Label Label62 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภท"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   1350
               TabIndex        =   189
               Top             =   1860
               Width           =   555
            End
            Begin VB.Label Label56 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3480
               TabIndex        =   173
               Top             =   720
               Width           =   375
            End
            Begin VB.Label Label37 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสประเภทเครื่องจักรกล"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   120
               TabIndex        =   137
               Top             =   1080
               Width           =   1785
            End
            Begin VB.Label Label36 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   780
               TabIndex        =   136
               Top             =   720
               Width           =   1095
            End
            Begin VB.Label Label35 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   930
               TabIndex        =   135
               Top             =   360
               Width           =   975
            End
            Begin VB.Label Label34 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   840
               TabIndex        =   134
               Top             =   1440
               Width           =   1065
            End
         End
         Begin VB.Frame fraACCR408 
            BackColor       =   &H00C0FFFF&
            Height          =   2430
            Left            =   180
            TabIndex        =   145
            Top             =   2070
            Width           =   5655
            Begin VB.ComboBox cboDataGroup 
               Height          =   315
               Index           =   2
               Left            =   2490
               TabIndex        =   193
               Text            =   "cboDataGroup"
               Top             =   1770
               Width           =   1485
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   11
               Left            =   2490
               Style           =   2  'Dropdown List
               TabIndex        =   176
               Top             =   1050
               Width           =   1485
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   7
               Left            =   2490
               Style           =   2  'Dropdown List
               TabIndex        =   147
               Top             =   690
               Width           =   1485
            End
            Begin VB.ComboBox cboBuildtype 
               Height          =   315
               Index           =   1
               Left            =   2490
               Style           =   2  'Dropdown List
               TabIndex        =   146
               Top             =   1410
               Width           =   3075
            End
            Begin EMS.SmartTextBox txtYearR408 
               Height          =   315
               Left            =   2490
               TabIndex        =   148
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label Label64 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภท"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1320
               TabIndex        =   194
               Top             =   1800
               Width           =   1095
            End
            Begin VB.Label Label58 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1350
               TabIndex        =   177
               Top             =   1110
               Width           =   1095
            End
            Begin VB.Label Label46 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1290
               TabIndex        =   151
               Top             =   750
               Width           =   1095
            End
            Begin VB.Label Label42 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1440
               TabIndex        =   150
               Top             =   360
               Width           =   975
            End
            Begin VB.Label Label41 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภทครุภัณฑ์อาคารสถานที่"
               Height          =   225
               Left            =   120
               TabIndex        =   149
               Top             =   1440
               Width           =   2295
            End
         End
         Begin VB.Frame fraACCR413 
            BackColor       =   &H00C0FFFF&
            Height          =   1995
            Left            =   210
            TabIndex        =   155
            Top             =   1320
            Width           =   5715
            Begin VB.OptionButton optOffEq 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ครุภัณฑ์สำนักงาน"
               Height          =   195
               Left            =   1410
               TabIndex        =   196
               Top             =   260
               Value           =   -1  'True
               Width           =   1575
            End
            Begin VB.OptionButton optSurvey 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ครุภัณฑ์สำรวจ"
               Height          =   195
               Left            =   3165
               TabIndex        =   195
               Top             =   260
               Width           =   1335
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   9
               Left            =   4515
               Style           =   1  'Graphical
               TabIndex        =   159
               Top             =   930
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   8
               Left            =   2595
               Style           =   1  'Graphical
               TabIndex        =   158
               Top             =   930
               Width           =   375
            End
            Begin VB.ComboBox cboOffeq 
               Height          =   315
               Index           =   2
               Left            =   1410
               Style           =   2  'Dropdown List
               TabIndex        =   156
               Top             =   570
               Width           =   4125
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   8
               Left            =   1410
               TabIndex        =   160
               Top             =   930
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
               Index           =   9
               Left            =   3345
               TabIndex        =   161
               Top             =   930
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtOffEqNoR413 
               Height          =   315
               Index           =   0
               Left            =   1410
               TabIndex        =   164
               Top             =   1320
               Width           =   1725
               _ExtentX        =   3043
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
            Begin EMS.SmartTextBox txtOffEqNoR413 
               Height          =   315
               Index           =   1
               Left            =   3600
               TabIndex        =   165
               Top             =   1320
               Width           =   1725
               _ExtentX        =   3043
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin VB.Label Label53 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3285
               TabIndex        =   167
               Top             =   1380
               Width           =   180
            End
            Begin VB.Label Label52 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "หมายเลขครุภัณฑ์"
               Height          =   195
               Left            =   90
               TabIndex        =   166
               Top             =   1380
               Width           =   1200
            End
            Begin VB.Label Label50 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3045
               TabIndex        =   163
               Top             =   990
               Width           =   180
            End
            Begin VB.Label Label49 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ตรวจรับ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   405
               TabIndex        =   162
               Top             =   990
               Width           =   885
            End
            Begin VB.Label Label23 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภทครุภัณฑ์"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   180
               TabIndex        =   157
               Top             =   630
               Width           =   1110
            End
         End
         Begin VB.Frame fraACCR401 
            BackColor       =   &H00C0FFFF&
            Height          =   1875
            Left            =   90
            TabIndex        =   29
            Top             =   1410
            Width           =   5655
            Begin VB.ComboBox cboMonthR401 
               Height          =   315
               Index           =   1
               Left            =   3960
               Style           =   2  'Dropdown List
               TabIndex        =   168
               Top             =   660
               Width           =   1485
            End
            Begin VB.CommandButton cmdMech 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   2760
               TabIndex        =   40
               Top             =   1380
               Width           =   375
            End
            Begin VB.CommandButton cmdMech 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   2760
               TabIndex        =   33
               Top             =   1020
               Width           =   375
            End
            Begin VB.ComboBox cboMonthR401 
               Height          =   315
               Index           =   0
               Left            =   1980
               Style           =   2  'Dropdown List
               TabIndex        =   31
               Top             =   660
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtMechName 
               Height          =   315
               Index           =   0
               Left            =   3195
               TabIndex        =   34
               TabStop         =   0   'False
               Top             =   1020
               Width           =   2280
               _ExtentX        =   4022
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
            Begin MSMask.MaskEdBox mskMechCode 
               Height          =   315
               Index           =   0
               Left            =   1980
               TabIndex        =   35
               Top             =   1035
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   2
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearR401 
               Height          =   315
               Left            =   1980
               TabIndex        =   36
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtMechName 
               Height          =   315
               Index           =   1
               Left            =   3210
               TabIndex        =   41
               TabStop         =   0   'False
               Top             =   1380
               Width           =   2280
               _ExtentX        =   4022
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
            Begin MSMask.MaskEdBox mskMechCode 
               Height          =   315
               Index           =   1
               Left            =   1980
               TabIndex        =   42
               Top             =   1395
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   2
               PromptChar      =   "_"
            End
            Begin VB.Label Label54 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3540
               TabIndex        =   169
               Top             =   690
               Width           =   315
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   840
               TabIndex        =   43
               Top             =   1440
               Width           =   1065
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   930
               TabIndex        =   39
               Top             =   360
               Width           =   975
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   780
               TabIndex        =   38
               Top             =   690
               Width           =   1095
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสประเภทเครื่องจักรกล"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   120
               TabIndex        =   37
               Top             =   1080
               Width           =   1785
            End
         End
         Begin VB.Frame fraACCR405 
            BackColor       =   &H00C0FFFF&
            Height          =   1485
            Left            =   60
            TabIndex        =   120
            Top             =   2340
            Width           =   5655
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   8
               Left            =   3870
               Style           =   2  'Dropdown List
               TabIndex        =   170
               Top             =   780
               Width           =   1485
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   4
               Left            =   1830
               Style           =   2  'Dropdown List
               TabIndex        =   121
               Top             =   780
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearR405 
               Height          =   315
               Left            =   1830
               TabIndex        =   122
               Top             =   390
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label Label55 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3360
               TabIndex        =   171
               Top             =   810
               Width           =   375
            End
            Begin VB.Label Label28 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   570
               TabIndex        =   124
               Top             =   840
               Width           =   1125
            End
            Begin VB.Label Label27 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   750
               TabIndex        =   123
               Top             =   450
               Width           =   975
            End
         End
         Begin VB.OptionButton optRent3 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ทั้งหมด"
            Height          =   315
            Left            =   4080
            TabIndex        =   186
            Top             =   660
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.ComboBox cboTask 
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   76
            Top             =   1020
            Visible         =   0   'False
            Width           =   2385
         End
         Begin VB.OptionButton optRent2 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เครื่องจักรสนับสนุน"
            Height          =   315
            Left            =   2130
            TabIndex        =   75
            Top             =   660
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.OptionButton optRent1 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เครื่องจักรให้เช่า"
            Height          =   315
            Left            =   390
            TabIndex        =   74
            Top             =   660
            Value           =   -1  'True
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Frame fraACCR412 
            BackColor       =   &H00C0FFFF&
            Height          =   825
            Left            =   120
            TabIndex        =   152
            Top             =   2730
            Width           =   5655
            Begin EMS.SmartTextBox txtYearR412 
               Height          =   315
               Left            =   1980
               TabIndex        =   153
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label Label51 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   930
               TabIndex        =   154
               Top             =   360
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR403 
            BackColor       =   &H00C0FFFF&
            Height          =   3315
            Left            =   180
            TabIndex        =   78
            Top             =   960
            Width           =   5655
            Begin VB.ComboBox cboDeprecFlag 
               Height          =   315
               Left            =   1470
               Style           =   2  'Dropdown List
               TabIndex        =   197
               Top             =   2670
               Width           =   2925
            End
            Begin VB.ComboBox cboIntangible 
               Height          =   315
               ItemData        =   "frmACCM408.frx":0134
               Left            =   3390
               List            =   "frmACCM408.frx":015C
               Style           =   2  'Dropdown List
               TabIndex        =   187
               Top             =   390
               Width           =   1665
            End
            Begin EMS.SmartTextBox txtEq_no_fr_Accr403 
               Height          =   315
               Left            =   2070
               TabIndex        =   79
               Top             =   1590
               Width           =   1155
               _ExtentX        =   2037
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
            Begin EMS.SmartTextBox txt_HEqNo_Accr403 
               Height          =   315
               Left            =   1470
               TabIndex        =   86
               TabStop         =   0   'False
               Top             =   1590
               Width           =   465
               _ExtentX        =   820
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
            Begin VB.ComboBox cboOffeq 
               Height          =   315
               Index           =   0
               Left            =   1470
               Style           =   2  'Dropdown List
               TabIndex        =   102
               Top             =   1200
               Width           =   3885
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   0
               Left            =   1470
               Style           =   2  'Dropdown List
               TabIndex        =   85
               Top             =   780
               Width           =   1485
            End
            Begin VB.ComboBox cbomonth 
               Height          =   315
               Index           =   1
               Left            =   3390
               Style           =   2  'Dropdown List
               TabIndex        =   84
               Top             =   780
               Width           =   1485
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   5
               Left            =   4700
               Style           =   1  'Graphical
               TabIndex        =   83
               Top             =   1950
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   4
               Left            =   2640
               Style           =   1  'Graphical
               TabIndex        =   82
               Top             =   1950
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   7
               Left            =   4700
               Style           =   1  'Graphical
               TabIndex        =   81
               Top             =   2310
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   6
               Left            =   2640
               Style           =   1  'Graphical
               TabIndex        =   80
               Top             =   2310
               Width           =   375
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   4
               Left            =   1470
               TabIndex        =   87
               Top             =   1950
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
               Index           =   5
               Left            =   3525
               TabIndex        =   88
               Top             =   1950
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
               Index           =   6
               Left            =   1470
               TabIndex        =   89
               Top             =   2310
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
               Index           =   7
               Left            =   3525
               TabIndex        =   90
               Top             =   2310
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearR403 
               Height          =   315
               Left            =   1470
               TabIndex        =   95
               Top             =   390
               Width           =   615
               _ExtentX        =   1085
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txt_HEqNo2_Accr403 
               Height          =   315
               Left            =   3525
               TabIndex        =   99
               TabStop         =   0   'False
               Top             =   1590
               Width           =   465
               _ExtentX        =   820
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
            Begin EMS.SmartTextBox txtEq_no_to_Accr403 
               Height          =   315
               Left            =   4200
               TabIndex        =   100
               Top             =   1590
               Width           =   1155
               _ExtentX        =   2037
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin VB.Label Label65 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทค่าเสื่อมฯ"
               Height          =   195
               Left            =   180
               TabIndex        =   198
               Top             =   2730
               Width           =   1185
            End
            Begin VB.Label lblIntangable 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภท"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   2705
               TabIndex        =   188
               Top             =   450
               Width           =   555
            End
            Begin VB.Label Label25 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3260
               TabIndex        =   106
               Top             =   1650
               Width           =   180
            End
            Begin VB.Label Label24 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "-"
               Height          =   195
               Left            =   4080
               TabIndex        =   105
               Top             =   1650
               Width           =   45
            End
            Begin VB.Label Label22 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "-"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1980
               TabIndex        =   104
               Top             =   1650
               Width           =   45
            End
            Begin VB.Label Label21 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขครุภัณฑ์"
               Height          =   195
               Left            =   165
               TabIndex        =   101
               Top             =   1650
               Width           =   1200
            End
            Begin VB.Label Label20 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทครุภัณฑ์"
               Height          =   195
               Left            =   255
               TabIndex        =   103
               Top             =   1260
               Width           =   1110
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3080
               TabIndex        =   98
               Top             =   840
               Width           =   180
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   975
               TabIndex        =   97
               Top             =   840
               Width           =   390
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   495
               TabIndex        =   96
               Top             =   450
               Width           =   870
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3195
               TabIndex        =   94
               Top             =   2010
               Width           =   180
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ตรวจรับ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   480
               TabIndex        =   93
               Top             =   2010
               Width           =   885
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3195
               TabIndex        =   92
               Top             =   2370
               Width           =   180
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่จำหน่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   480
               TabIndex        =   91
               Top             =   2370
               Width           =   885
            End
         End
         Begin VB.Label Label12 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ประเภทงาน"
            Height          =   225
            Left            =   420
            TabIndex        =   77
            Top             =   1020
            Width           =   855
         End
      End
      Begin VB.Frame franame 
         BackColor       =   &H00FFFFFF&
         Height          =   735
         Left            =   5640
         TabIndex        =   2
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
            Left            =   60
            TabIndex        =   3
            Top             =   120
            Width           =   5595
         End
      End
      Begin MSComctlLib.TreeView treeReport 
         Height          =   6135
         Left            =   150
         TabIndex        =   4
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
      Left            =   5640
      Top             =   6690
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCM408"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCM408"
Private Const SCREEN_ID = "ACCM408"
Private Const TITLE_NAME = "รายงานสินทรัพย์"

Private Const TEXT_CBO_STATUS_FOR_ALL = "ทั้งหมด"

Private loadCboEqPass() As Boolean
Private loadCboBdPass() As Boolean

Private rpt As clsReport
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long
Private mstrBuget_type As String
Private StrService_Opt As String
Dim FlagLoad_Record As Boolean
Private mOrgID As String
Private mOrgcodeF123 As String
Private mOrgcodeF104_fr As String
Private mOrgcodeF104_to As String
Private mrecord_code() As String
Private mCurent_key_Report As String
Private mrecord_id As String
Private mOrgtask() As String
Private Type TypeRecord
    REG_TYPE_ID As String
    REG_TYPE_CODE As String
    REG_TYPE_NAME As String
End Type
Private mArRecord() As TypeRecord
Private Const mConstMachineFormat13 = "__-_____-____-__"
Private mDoh_ID As String
Private marrBookBank As CgrdArray
Dim FlagSelectRpt As Boolean
Dim mScreen_ID As String
Dim mCon_id As String
Private mClsOrg As clsOrg
Private mOffTypeData() As OffEqType
Private mOffTypeData2() As BuildingType
Private mEqProductType As Enum_EqProductType
Private mAssetOffEqID As String

Private Sub cboOffeq_Click(Index As Integer)
On Error GoTo ErrHandle

   If cboOffeq(Index).listindex < 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case Index
      Case 0
         If cboOffeq(Index).Text = TEXT_CBO_STATUS_FOR_ALL Then
            txtEq_no_fr_Accr403.Text = ""
            txtEq_no_to_Accr403.Text = ""
            txt_HEqNo_Accr403.Text = ""
            txt_HEqNo2_Accr403.Text = ""
            txtEq_no_fr_Accr403.Locked = True
            txtEq_no_to_Accr403.Locked = True
         Else
            txt_HEqNo_Accr403.Text = mOffTypeData(cboOffeq(Index).listindex).Code
            txt_HEqNo2_Accr403.Text = mOffTypeData(cboOffeq(Index).listindex).Code
            txtEq_no_fr_Accr403.Locked = False
            txtEq_no_to_Accr403.Locked = False
         End If
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOffeq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If chkToFile.value = CHK_TRUE Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & mCurent_key_Report & ".csv" 'treeReport.SelectedItem.Key & ".csv"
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

Private Sub cmdAssetOffEq_Click(Index As Integer)
On Error GoTo ErrHandle
   
      If mEqProductType = OFFICE Then  'Report ACCR419,  ACCR420
           Dim frmAssetOffEq As frmACCS425s
           
           Set frmAssetOffEq = New frmACCS425s
           frmAssetOffEq.RptCondition = True
           If Index = 0 Then
                frmAssetOffEq.OffTypeFr = Trim(txtEqTypeCode(0).Text)
                frmAssetOffEq.OffTypeTo = Trim(txtEqTypeCode(1).Text)
           Else
                frmAssetOffEq.OffTypeFr = Trim(txtEqTypeCode(2).Text)
                frmAssetOffEq.OffTypeTo = Trim(txtEqTypeCode(3).Text)
           End If
           Load frmAssetOffEq
           frmAssetOffEq.show vbModal
           
           If Not frmAssetOffEq.P_SELECTED Then
              GoTo BEFORE_EXIT
           End If
           
           txtAssetOffEqCode(Index).Text = frmAssetOffEq.P_ASSET_OFF_EQ_CODE
           txtAssetOffEqName(Index).Text = frmAssetOffEq.P_ASSET_OFF_EQ_NAME
           mAssetOffEqID = frmAssetOffEq.P_ASSET_OFF_EQ_ID
        
   Else 'Report ACCR421,  ACCR422
           Dim frmAssetSurvey As frmACCS422s
           
           Set frmAssetSurvey = New frmACCS422s
           frmAssetSurvey.RptCondition = True
           If Index = 0 Then
                frmAssetSurvey.SurveyTypeFr = Trim(txtEqTypeCode(0).Text)
                frmAssetSurvey.SurveyTypeTo = Trim(txtEqTypeCode(1).Text)
           Else
                frmAssetSurvey.SurveyTypeFr = Trim(txtEqTypeCode(2).Text)
                frmAssetSurvey.SurveyTypeTo = Trim(txtEqTypeCode(3).Text)
           End If
           Load frmAssetSurvey
           frmAssetSurvey.show vbModal
           
           If Not frmAssetSurvey.P_SELECTED Then
              GoTo BEFORE_EXIT
           End If
           
           txtAssetOffEqCode(Index).Text = frmAssetSurvey.P_ASSET_SURVEY_CODE
           txtAssetOffEqName(Index).Text = frmAssetSurvey.P_ASSET_SURVEY_NAME
           mAssetOffEqID = frmAssetSurvey.P_ASSET_SURVEY_ID

    End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAssetOffEq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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

Private Sub cmdDoh_id_Click(Index As Integer)
On Error GoTo ErrHandle

   If Not OnClickSearchDohNO(mskDoh_id(Index)) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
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



Private Sub cmdEqType_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call OnCmdEqTypeClick(mEqProductType, txtEqTypeCode(Index), txtEqTypeName(Index))
   
   If Index = 0 Then
        txtAssetOffEqCode(0).Text = ""
        mAssetOffEqID = ""
        txtAssetOffEqName(0).Text = ""
        txtAssetOffEqCode(1).Text = ""
        txtAssetOffEqCode(1).id = ""
        txtAssetOffEqName(1).Text = ""
        If txtEqTypeCode(Index).Text <> "" Then
            txtAssetOffEqCode(0).Enabled = True
            cmdAssetOffEq(0).Enabled = True
        Else
            txtAssetOffEqCode(0).Enabled = False
            cmdAssetOffEq(0).Enabled = False
        End If
   ElseIf Index = 2 Then
        txtAssetOffEqCode(1).Text = ""
        mAssetOffEqID = ""
        txtAssetOffEqName(1).Text = ""
        If txtEqTypeCode(Index).Text <> "" Then
            txtAssetOffEqCode(1).Enabled = True
            cmdAssetOffEq(1).Enabled = True
        Else
            txtAssetOffEqCode(1).Enabled = False
            cmdAssetOffEq(1).Enabled = False
        End If
   End If
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(mskOrgID(Index), txtOrgName(Index))
   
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

Private Sub cmdPreview_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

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

Private Function Validate_date_Preview() As Boolean
   
   Dim enErrType As Enum_ErrorType
   
   Validate_date_Preview = False
   
   Select Case mCurent_key_Report '
      Case "ACCR401", "ACCR414"

         If Not AccValidate_Lengh(txtYearR401.Text, "ปีงบประมาณ", 4, 4, True) Then
            mLock.UnlockUI
            Call CtrlSetFocus(txtYearR401)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cboMonthR401(0), cboMonthR401(1), txtYearR401, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cboMonthR401(0), cboMonthR401(1), enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_TextBox_FromTo(mskMechCode(0), mskMechCode(1), "รหัสประเภทเครื่องจักรกล (จาก)", "รหัสประเภทเครื่องจักรกล (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskMechCode(0), mskMechCode(1), enErrType)
            GoTo BEFORE_EXIT
         End If
         If Len(Trim(mskMechCode(0).Text)) <> 0 Then
            If Not AccValidate_Lengh(mskMechCode(0).Text, "รหัสประเภทเครื่องจักรกล (จาก)", 2, 2, True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(0))
               GoTo BEFORE_EXIT
            End If
            If Not GetEqTypeCode_Acc(mskMechCode(0), txtMechName(0)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(0))
               GoTo BEFORE_EXIT
            End If
         End If
         If Len(Trim(mskMechCode(1).Text)) <> 0 Then
            If Not AccValidate_Lengh(mskMechCode(1).Text, "รหัสประเภทเครื่องจักรกล (ถึง)", 2, 2, True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(1))
               GoTo BEFORE_EXIT
            End If
            If Not GetEqTypeCode_Acc(mskMechCode(1), txtMechName(1)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(1))
               GoTo BEFORE_EXIT
            End If
         End If

               
'=================================================================
      Case "ACCR402", "ACCR415"
         
         If Not AccValidate_Lengh(txtYearR402.Text, "ปีงบประมาณ", 4, 4, True) Then
            mLock.UnlockUI
            Call CtrlSetFocus(txtYearR402)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cboMonthR402, cboMonth2R402, txtYearR402, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cboMonthR402, cboMonth2R402, enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not Global_Validate_OrgCode_FromTo(mskOrgID(0), mskOrgID(1), txtOrgName(0), txtOrgName(1), False) Then
            mLock.UnlockUI
            Call CtrlSetFocus(mskOrgID(0))
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_TextBox_FromTo(mskMechCode(4), mskMechCode(5), "รหัสประเภทเครื่องจักรกล (จาก)", "รหัสประเภทเครื่องจักรกล (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskMechCode(4), mskMechCode(5), enErrType)
            GoTo BEFORE_EXIT
         End If
         If Len(Trim(mskMechCode(4).Text)) <> 0 Then
            If Not AccValidate_Lengh(mskMechCode(4).Text, "รหัสประเภทเครื่องจักรกล (จาก)", 2, 2, True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(4))
               GoTo BEFORE_EXIT
            End If
            If Not GetEqTypeCode_Acc(mskMechCode(4), txtMechName(4)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(4))
               GoTo BEFORE_EXIT
            End If
         End If
         If Len(Trim(mskMechCode(5).Text)) <> 0 Then
            If Not AccValidate_Lengh(mskMechCode(5).Text, "รหัสประเภทเครื่องจักรกล (ถึง)", 2, 2, True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(5))
               GoTo BEFORE_EXIT
            End If
            If Not GetEqTypeCode_Acc(mskMechCode(5), txtMechName(5)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(5))
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Not Validate_MskMachine(mskDoh_id(0), False, "หมายเลขเครื่องจักรกล") Then
            mLock.UnlockUI
            Call CtrlSetFocus(mskDoh_id(0))
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ตรวจรับ (จาก)", "วันที่ตรวจรับ (ถึง)", False, False, False, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskDate(0), mskDate(1), enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่จำหน่าย (จาก)", "วันที่จำหน่าย (ถึง)", False, False, False, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskDate(2), mskDate(3), enErrType)
            GoTo BEFORE_EXIT
         End If
               
               
'=================================================================

      Case "ACCR403", "ACCR416"
   
         If Not AccValidate_BudgetYear(txtYearR403.Text, , True) Then
            mLock.UnlockUI
            If txtYearR403.Visible And txtYearR403.Enabled Then
               txtYearR403.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
            
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cbomonth(0), cbomonth(1), txtYearR403, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cbomonth(0), cbomonth(1), enErrType)
            GoTo BEFORE_EXIT
         End If
            
         If Not AccValidate_TextBox_FromTo(txtEq_no_fr_Accr403, txtEq_no_to_Accr403, "หมายเลขครุภัณฑ์ (จาก)", "หมายเลขครุภัณฑ์ (ถึง)", False, False, , enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(txtEq_no_fr_Accr403, txtEq_no_to_Accr403, enErrType)
            GoTo BEFORE_EXIT
         End If
            
         If Not AccValidate_Date_FromTo_Ex(mskDate(4), mskDate(5), "วันที่ตรวจรับ (จาก)", "วันที่ตรวจรับ (ถึง)", False, False, False, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskDate(4), mskDate(5), enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(6), mskDate(7), "วันที่จำหน่าย (จาก)", "วันที่จำหน่าย (ถึง)", False, False, False, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskDate(6), mskDate(7), enErrType)
            GoTo BEFORE_EXIT
         End If
            
               
'=================================================================

      Case "ACCR404"
         
         If Not AccValidate_BudgetYear(txtYearR404.Text, , True) Then
            mLock.UnlockUI
            Call CtrlSetFocus(txtYearR404)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cbomonth(2), cbomonth(3), txtYearR404, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cbomonth(2), cbomonth(3), enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_TextBox_FromTo(txtEq_no_fr_Accr404, txtEq_no_to_Accr404, "หมายเลขครุภัณฑ์ (จาก)", "หมายเลขครุภัณฑ์ (ถึง)", False, False, , enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(txtEq_no_fr_Accr404, txtEq_no_to_Accr404, enErrType)
            GoTo BEFORE_EXIT
         End If


'=================================================================

      Case "ACCR405"
      
         If Not AccValidate_BudgetYear(txtYearR405.Text, , True) Then
            mLock.UnlockUI
            Call CtrlSetFocus(txtYearR405)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cbomonth(4), cbomonth(8), txtYearR405, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cbomonth(4), cbomonth(8), enErrType)
            GoTo BEFORE_EXIT
         End If
            
               
'=================================================================

      Case "ACCR406"
            
         If Not AccValidate_BudgetYear(txtYearR406.Text, , True) Then
            mLock.UnlockUI
            Call CtrlSetFocus(txtYearR406)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cbomonth(5), cbomonth(9), txtYearR406, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cbomonth(5), cbomonth(9), enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_TextBox_FromTo(mskMechCode(2), mskMechCode(3), "รหัสประเภทเครื่องจักรกล (จาก)", "รหัสประเภทเครื่องจักรกล (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskMechCode(2), mskMechCode(3), enErrType)
            GoTo BEFORE_EXIT
         End If
         If Len(Trim(mskMechCode(2).Text)) <> 0 Then
            If Not AccValidate_Lengh(mskMechCode(2).Text, "รหัสประเภทเครื่องจักรกล (จาก)", 2, 2, True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(2))
               GoTo BEFORE_EXIT
            End If
            If Not GetEqTypeCode_Acc(mskMechCode(2), txtMechName(2)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(2))
               GoTo BEFORE_EXIT
            End If
         End If
         If Len(Trim(mskMechCode(3).Text)) <> 0 Then
            If Not AccValidate_Lengh(mskMechCode(3).Text, "รหัสประเภทเครื่องจักรกล (ถึง)", 2, 2, True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(3))
               GoTo BEFORE_EXIT
            End If
            If Not GetEqTypeCode_Acc(mskMechCode(3), txtMechName(3)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(3))
               GoTo BEFORE_EXIT
            End If
         End If


'=================================================================

      Case "ACCR407", "ACCR417"

         If Not AccValidate_BudgetYear(txtYearR407.Text, , True) Then
            mLock.UnlockUI
            Call CtrlSetFocus(txtYearR407)
            GoTo BEFORE_EXIT
         End If
           
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cbomonth(6), cbomonth(10), txtYearR407, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cbomonth(6), cbomonth(10), enErrType)
            GoTo BEFORE_EXIT
         End If

            
'=================================================================

      Case "ACCR408"
            
         If Not AccValidate_BudgetYear(txtYearR408.Text, , True) Then
            mLock.UnlockUI
            Call CtrlSetFocus(txtYearR408)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cbomonth(7), cbomonth(11), txtYearR408, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cbomonth(7), cbomonth(11), enErrType)
            GoTo BEFORE_EXIT
         End If


'=================================================================

      Case "ACCR409"
                    
         If Not AccValidate_BudgetYear(txtYearR406.Text, , True) Then
            mLock.UnlockUI
            Call CtrlSetFocus(txtYearR406)
            GoTo BEFORE_EXIT
         End If
                 
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cbomonth(5), cbomonth(9), txtYearR406, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cbomonth(5), cbomonth(9), enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_TextBox_FromTo(mskMechCode(2), mskMechCode(3), "รหัสประเภทเครื่องจักรกล (จาก)", "รหัสประเภทเครื่องจักรกล (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskMechCode(2), mskMechCode(3), enErrType)
            GoTo BEFORE_EXIT
         End If
         If Len(Trim(mskMechCode(2).Text)) <> 0 Then
            If Not AccValidate_Lengh(mskMechCode(2).Text, "รหัสประเภทเครื่องจักรกล (จาก)", 2, 2, True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(2))
               GoTo BEFORE_EXIT
            End If
            If Not GetEqTypeCode_Acc(mskMechCode(2), txtMechName(2)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(2))
               GoTo BEFORE_EXIT
            End If
         End If
         If Len(Trim(mskMechCode(3).Text)) <> 0 Then
            If Not AccValidate_Lengh(mskMechCode(3).Text, "รหัสประเภทเครื่องจักรกล (ถึง)", 2, 2, True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(3))
               GoTo BEFORE_EXIT
            End If
            If Not GetEqTypeCode_Acc(mskMechCode(3), txtMechName(3)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskMechCode(3))
               GoTo BEFORE_EXIT
            End If
         End If


'=================================================================

            Case "ACCR410", "ACCR418"
      
               If Not AccValidate_BudgetYear(txtYearR407.Text, , True) Then
                  mLock.UnlockUI
                  Call CtrlSetFocus(txtYearR407)
                  GoTo BEFORE_EXIT
               End If
               
               If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cbomonth(6), cbomonth(10), txtYearR407, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
                  mLock.UnlockUI
                  Call CtrlSetFocusFromTo(cbomonth(6), cbomonth(10), enErrType)
                  GoTo BEFORE_EXIT
               End If
               
'=================================================================

            Case "ACCR411", "ACCR423", "ACCR424"
               
               If Not AccValidate_BudgetYear(txtYearR408.Text, , True) Then
                  mLock.UnlockUI
                  Call CtrlSetFocus(txtYearR408)
                  GoTo BEFORE_EXIT
               End If

               If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cbomonth(7), cbomonth(11), txtYearR408, "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
                  mLock.UnlockUI
                  Call CtrlSetFocusFromTo(cbomonth(7), cbomonth(11), enErrType)
                  GoTo BEFORE_EXIT
               End If
               
'=================================================================

            Case "ACCR412"
               
               If Not AccValidate_BudgetYear(txtYearR412.Text, , True) Then
                  mLock.UnlockUI
                  Call CtrlSetFocus(txtYearR412)
                  GoTo BEFORE_EXIT
               End If

'=================================================================

      Case "ACCR413"
      
         If cboOffeq(2).listindex < 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทครุภัณฑ์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            Call CtrlSetFocus(cboOffeq(2))
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(8), mskDate(9), "วันที่ตรวจรับ (จาก)", "วันที่ตรวจรับ " & "(ถึง)", False, False, False, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskDate(8), mskDate(9), enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_TextBox_FromTo(txtOffEqNoR413(0), txtOffEqNoR413(1), "หมายเลขครุภัณฑ์ (จาก)", "หมายเลขครุภัณฑ์ (ถึง)", False, False, , enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(txtOffEqNoR413(0), txtOffEqNoR413(1), enErrType)
            GoTo BEFORE_EXIT
         End If


'=================================================================

      Case "ACCR419", "ACCR421"
      
            If Not AccValidate_BudgetYear(txtBudgetYear(0).Text, , True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(txtBudgetYear(0))
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cboBudgetMonth(0), cboBudgetMonth(1), txtBudgetYear(0), "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
               mLock.UnlockUI
               Call CtrlSetFocusFromTo(cboBudgetMonth(0), cboBudgetMonth(1), enErrType)
               GoTo BEFORE_EXIT
            End If
            
            If Not AccValidate_TextBox_FromTo(txtEqTypeCode(0), txtEqTypeCode(1), "รหัสประเภทครุภัณฑ์ (จาก)", "รหัสประเภทครุภัณฑ์ (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
               mLock.UnlockUI
               Call CtrlSetFocusFromTo(txtEqTypeCode(0), txtEqTypeCode(1), enErrType)
               GoTo BEFORE_EXIT
            End If
            If Len(Trim(txtEqTypeCode(0).Text)) <> 0 Then
               If Not GetOffSurveyEqType(mEqProductType, txtEqTypeCode(0), txtEqTypeName(0)) Then
                  mLock.UnlockUI
                  Call CtrlSetFocus(txtEqTypeCode(0))
                  GoTo BEFORE_EXIT
               End If
            End If
            If Len(Trim(txtEqTypeCode(1).Text)) <> 0 Then
               If Not GetOffSurveyEqType(mEqProductType, txtEqTypeCode(1), txtEqTypeName(1)) Then
                  mLock.UnlockUI
                  Call CtrlSetFocus(txtEqTypeCode(1))
                  GoTo BEFORE_EXIT
               End If
            End If
               
            
'=================================================================

      Case "ACCR420", "ACCR422"
         If Not AccValidate_BudgetYear(txtBudgetYear(1).Text, , True) Then
            mLock.UnlockUI
            Call CtrlSetFocus(txtBudgetYear(1))
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cboBudgetMonth(2), cboBudgetMonth(3), txtBudgetYear(1), "เดือน (จาก)", "เดือน (ถึง)", False, enErrType, True) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(cboBudgetMonth(2), cboBudgetMonth(3), enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_TextBox_FromTo(txtEqTypeCode(2), txtEqTypeCode(3), "รหัสประเภทครุภัณฑ์ (จาก)", "รหัสประเภทครุภัณฑ์ (ถึง)", False, False, TextBoxStyle_String, enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(txtEqTypeCode(2), txtEqTypeCode(3), enErrType)
            GoTo BEFORE_EXIT
         End If
         If Len(Trim(txtEqTypeCode(2).Text)) <> 0 Then
            If Not GetOffSurveyEqType(mEqProductType, txtEqTypeCode(2), txtEqTypeName(2)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(txtEqTypeCode(2))
               GoTo BEFORE_EXIT
            End If
         End If
         If Len(Trim(txtEqTypeCode(3).Text)) <> 0 Then
            If Not GetOffSurveyEqType(mEqProductType, txtEqTypeCode(3), txtEqTypeName(3)) Then
               mLock.UnlockUI
               Call CtrlSetFocus(txtEqTypeCode(3))
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(10), mskDate(11), "วันที่ตรวจรับ (จาก)", "วันที่ตรวจรับ (ถึง)", False, False, , enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskDate(10), mskDate(11), enErrType)
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(12), mskDate(13), "วันที่จำหน่าย (จาก)", "วันที่จำหน่าย (ถึง)", False, False, , enErrType) Then
            mLock.UnlockUI
            Call CtrlSetFocusFromTo(mskDate(12), mskDate(13), enErrType)
            GoTo BEFORE_EXIT
         End If

'=================================================================

   End Select

Validate_date_Preview = True
BEFORE_EXIT:
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Debug.Print "cmdPrint_Click", treeReport.SelectedItem.Text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_date_Preview Then
      GoTo BEFORE_EXIT
   End If
   If chkToFile.value And txtToFile.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " Part File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
      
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
   Set frmPrintDialog.vsPrinterObject = frmPreview.mSVSP.VSPrinterObj
   mLock.UnlockUI
   frmPrintDialog.show vbModal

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
   If Not mLock.lockUI Then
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

   
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadCbo()
On Error GoTo ErrHandle
      
   ReDim loadCboEqPass(2) As Boolean
   ReDim loadCboBdPass(1) As Boolean
   
   Call LoadCboOrgListTask(cboTask, mOrgtask)

   Call LoadComboBudgetMonth(cboMonthR401(0), , True)
   Call LoadComboBudgetMonth(cboMonthR401(1), , True)
   Call LoadComboBudgetMonth(cboMonthR402, , True)
   Call LoadComboBudgetMonth(cboMonth2R402, , True)
   'ACCR403'
   Call LoadComboBudgetMonth(cbomonth(0), , True)
   Call LoadComboBudgetMonth(cbomonth(1), , True)
   If LoadCboOffEqType(cboOffeq(0), mOffTypeData, True, False) Then loadCboEqPass(0) = True
   'ACCR404'
   Call LoadComboBudgetMonth(cbomonth(2), , True)
   Call LoadComboBudgetMonth(cbomonth(3), , True)
   If LoadCboBuildingType(cboBuildtype(0), mOffTypeData2, True, , False) Then loadCboBdPass(0) = True
   'ACCR405'
   Call LoadComboBudgetMonth(cbomonth(4), , True)
   Call LoadComboBudgetMonth(cbomonth(8), , True)
   'ACCR406'
   Call LoadComboBudgetMonth(cbomonth(5), , True)
   Call LoadComboBudgetMonth(cbomonth(9), , True)
   'ACCR407'
   Call LoadComboBudgetMonth(cbomonth(6), , True)
   Call LoadComboBudgetMonth(cbomonth(10), , True)
   If LoadCboOffEqType(cboOffeq(1), mOffTypeData, True, False) Then loadCboEqPass(1) = True
   'ACCR408'
   Call LoadComboBudgetMonth(cbomonth(7), , True)
   Call LoadComboBudgetMonth(cbomonth(11), , True)
   If LoadCboBuildingType(cboBuildtype(1), mOffTypeData2, True, , False) Then loadCboBdPass(1) = True
   'ACCR413
   If LoadCboOffEqType(cboOffeq(2), mOffTypeData, True, False) Then loadCboEqPass(2) = True
   'ACCR419
   Call LoadComboBudgetMonth(cboBudgetMonth(0), , True)
   Call LoadComboBudgetMonth(cboBudgetMonth(1), , True)
   'ACCR420
   Call LoadComboBudgetMonth(cboBudgetMonth(2), , True)
   Call LoadComboBudgetMonth(cboBudgetMonth(3), , True)
   
   Dim i As Integer
   For i = 0 To cboDataGroup.count - 1
     cboDataGroup(i).AddItem ("ทั้งหมด")
     cboDataGroup(i).AddItem ("เพิ่ม")
     cboDataGroup(i).AddItem ("ลด")
     cboDataGroup(i).listindex = 0
   Next i
   
   cboDeprecFlag.Clear
   cboDeprecFlag.AddItem ("ทั้งหมด")
   cboDeprecFlag.AddItem ("ครุภัณฑ์ที่มีการคิดค่าเสื่อมราคา")
   cboDeprecFlag.AddItem ("ครุภัณฑ์ที่ไม่มีการคิดค่าเสื่อมราคา")
   cboDeprecFlag.listindex = 0
      
   For i = 0 To cboEqAssetType.count - 1
      cboEqAssetType(i).Clear
      cboEqAssetType(i).AddItem EQ_ASSET_TYPE_GENERAL_DESC
      cboEqAssetType(i).AddItem EQ_ASSET_TYPE_INTANGIBLE_DESC
      cboEqAssetType(i).listindex = 0
   Next i
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCbo")
   Err.Raise gErrhandler.LastErrNo, "LoadCbo", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim i As Long
   
   Set mLock = New clsLockUI
   Set mClsOrg = New clsOrg
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
     
'   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
'   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   
   Call InitForm_Style(Me, True, True)
   
   mScreen_ID = SCREEN_ID & "-" & gCurrBudgetEquipType
   Call SetHideFra
   For i = 1 To 12
'      cboMonth.AddItem LongMonthTH(i)
   Next i
   '//***  แยกเงื่อนไขขอ Report
   Select Case Trim(frmMain.lblBudEquipType.Caption)
      Case "ทั้งหมด" 'งานเงินทุน
         Call LoadReportIn_Buget
   End Select
   Call LoadReportIn_Buget
'   Call SetUI_Frmload
   Call LoadCbo
   FlagSelectRpt = False
   
   cmdPreview.Enabled = False
   cmdPrint.Enabled = False
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   mAssetOffEqID = ""
   
   
   Call SetTreePermission(SCREEN_ID, treeReport)
   Call InitCtrlProperty
   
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

Public Sub SetTreePermission(ByVal ScreenID As String, treeReport As TreeView, Optional ByVal pCurrBudgetEquipType As String)
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim Permission() As Type_Permission
   
   If Not CHECK_PERMISSION Then GoTo BEFORE_EXIT
   If Len(ScreenID) = 0 Then GoTo BEFORE_EXIT
   
   If Not SEC_GetPermission(ScreenID, Permission) Then GoTo BEFORE_EXIT
 '  If Permission Is Nothing Then GoTo BEFORE_EXIT
   For i = 1 To treeReport.Nodes.count
      treeReport.Nodes.Item(i).tag = gPERMISSION_DISABLED 'Error , Not found
      For j = 1 To UBound(Permission)
         If Permission(j).ObjectCode = (treeReport.Nodes.Item(i).key & pCurrBudgetEquipType) Then
            treeReport.Nodes.Item(i).tag = Permission(j).Status 'Found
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

'//** งานเงินทุน
Private Sub LoadReportIn_Buget()
On Error GoTo ErrHandle
Dim i As Integer
   
   Call SetHideFra
   i = 0
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "ACCM408", "รายงานสินทรัพย์"
   With treeReport
      .Nodes.Add "ACCM408", tvwChild, "ACCR401", (i + 1) & ". รายงานสรุปค่าเสื่อมราคาเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR402", (i + 1) & ". รายงานรายละเอียดค่าเสื่อมราคา เครื่องจักรกล"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR403", (i + 1) & ". รายงานรายละเอียดค่าเสื่อมราคา อุปกรณ์สำนักงาน"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR404", (i + 1) & ". รายงานรายละเอียดค่าเสื่อมราคา อาคารสถานที่"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR416", (i + 1) & ". รายงานรายละเอียดค่าเสื่อมราคา ครุภัณฑ์สำรวจ"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR405", (i + 1) & ". รายงานเพิ่ม / ลด ทรัพย์สินถาวร"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR406", (i + 1) & ". รายงาน ครุภัณฑ์เครื่องจักรกล เพิ่ม/ลด ระหว่างปี"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR407", (i + 1) & ". รายงาน ครุภัณฑ์อุปกรณ์สำนักงาน เพิ่ม/ลด ระหว่างปี"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR417", (i + 1) & ". รายงาน ครุภัณฑ์สำรวจ เพิ่ม / ลด ระหว่างปี"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR408", (i + 1) & ". รายงาน ครุภัณฑ์อาคารสถานที่ เพิ่ม/ลด ระหว่างปี"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR409", (i + 1) & ". รายงานกำไรขาดทุนจากการจำหน่าย เครื่องจักรกล"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR410", (i + 1) & ". รายงานกำไรขาดทุนจากการจำหน่าย อุปกรณ์สำนักงาน"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR418", (i + 1) & ". รายงานกำไรขาดทุนจากการจำหน่าย ครุภัณฑ์สำรวจ"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR411", (i + 1) & ". รายงานกำไรขาดทุนการจำหน่าย อาคารสถานที่"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR412", (i + 1) & ". รายงานสรุปยอดวัสดุคงเหลือประจำปี"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR413", (i + 1) & ". ทะเบียนคุมสินทรัพย์"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR414", (i + 1) & ". รายงานสรุปค่าเสื่อมราคา เครื่องจักรกล (รูปแบบที่ 2)"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR415", (i + 1) & ". รายงานรายละเอียดค่าเสื่อมราคา เครื่องจักรกล (รูปแบบที่ 2)"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR419", (i + 1) & ". รายงานสรุปค่าเสื่อมราคา ครุภัณฑ์สำนักงาน (รูปแบบที่ 2)"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR420", (i + 1) & ". รายงานรายละเอียดค่าเสื่อมราคา ครุภัณฑ์สำนักงาน (รูปแบบที่ 2)"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR421", (i + 1) & ". รายงานสรุปค่าเสื่อมราคา ครุภัณฑ์สำรวจ (รูปแบบที่ 2)"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR422", (i + 1) & ". รายงานรายละเอียดค่าเสื่อมราคา ครุภัณฑ์สำรวจ (รูปแบบที่ 2)"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR423", (i + 1) & ". รายงานสรุปค่าเสื่อมราคา อาคารสถานที่ (รูปแบบที่ 2)"
      i = i + 1
      .Nodes.Add "ACCM408", tvwChild, "ACCR424", (i + 1) & ". รายงานรายละเอียดค่าเสื่อมราคา อาคารสถานที่ (รูปแบบที่ 2)"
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
   Set frmACCM408 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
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

Private Sub TreenReportClick()
On Error GoTo ErrHandle
Dim tabIndex As Integer

   'ซ่อน
   Call SetHideFra
   
   mCurent_key_Report = treeReport.SelectedItem.key
   
   chkToFile.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdToFile.Enabled = False
   mAssetOffEqID = ""
'====================================
            optRent1.Visible = False
            optRent2.Visible = False
            optRent3.Visible = False
            cboTask.Visible = False
'====================================
           fraACCR401.Visible = False
           fraACCR402.Visible = False
           fraACCR403.Visible = False
           fraACCR404.Visible = False
           fraACCR405.Visible = False
           fraACCR406.Visible = False
           fraACCR407.Visible = False
           fraACCR408.Visible = False
           fraACCR412.Visible = False
           fraACCR413.Visible = False
           fraACCR419.Visible = False
           fraACCR420.Visible = False
'====================================
   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
      Case "ACCR401", "ACCR414"
            fraCondition.Visible = True
            fraACCR401.Visible = True
            optRent1.Visible = True
            optRent2.Visible = True
            optRent3.Visible = True
            cboTask.Visible = True
            Call SetPostion_2(fraACCR401)
            mLock.UnlockUI
            
            txtYearR401.Text = gUser.Default_Budget_Year
            If optRent1.Visible And optRent1.Enabled Then
               optRent1.SetFocus
            End If
'==========================================================
      Case "ACCR402", "ACCR415"
            fraCondition.Visible = True
            fraACCR402.Visible = True
            Call SetPostion(fraACCR402)
            mLock.UnlockUI
            mskOrgID(0).Text = Format_Org(gUser.ORG_FULLCODE)
            mskOrgID(0).tag = gUser.ORG_ID
            txtOrgName(0).Text = gUser.org_name
            mskOrgID(1).Text = Format_Org(gUser.ORG_FULLCODE)
            mskOrgID(1).tag = gUser.ORG_ID
            txtOrgName(1).Text = gUser.org_name
            If gUser.Org_Center <> "Y" Then
               mskOrgID(0).Enabled = False
               cmdOrg(0).Enabled = False
               mskOrgID(1).Enabled = False
               cmdOrg(1).Enabled = False
            End If
            
            txtYearR402.Text = gUser.Default_Budget_Year
            If txtYearR402.Visible And txtYearR402.Enabled Then
               txtYearR402.SetFocus
            End If
'==========================================================
      Case "ACCR403", "ACCR416"
            fraCondition.Visible = True
            fraACCR403.Visible = True
            Call SetPostion(fraACCR403)
            mLock.UnlockUI
                        
            If mCurent_key_Report = "ACCR416" Then
                If LoadCboSurveyType(cboOffeq(0), mOffTypeData, True, False) Then loadCboEqPass(0) = True
                
                cboIntangible.Clear
                cboIntangible.Visible = False
                lblIntangable.Visible = False
            Else
               If LoadCboOffEqType(cboOffeq(0), mOffTypeData, True, False) Then loadCboEqPass(0) = True
                              
               cboIntangible.Clear
               cboIntangible.AddItem "สินทรัพย์ทั่วไป"
               cboIntangible.AddItem "สินทรัพย์ไม่มีตัวตน"
               cboIntangible.listindex = 0
               cboIntangible.Visible = True
               lblIntangable.Visible = True
            End If
            
            If loadCboEqPass(0) Then cboOffeq(0).listindex = cboOffeq(0).ListCount - 1
            txt_HEqNo_Accr403.Text = ""
            txt_HEqNo2_Accr403.Text = ""
            cboDeprecFlag.listindex = 0
            txtYearR403.Text = gUser.Default_Budget_Year
            
            If txtYearR403.Visible And txtYearR403.Enabled Then
               txtYearR403.SetFocus
            End If
            
'==========================================================
       Case "ACCR404"
            fraCondition.Visible = True
            fraACCR404.Visible = True
            Call SetPostion(fraACCR404)
            mLock.UnlockUI
            
            If loadCboBdPass(0) Then cboBuildtype(0).listindex = cboBuildtype(0).ListCount - 1
            
            txtYearR404.Text = gUser.Default_Budget_Year
            
            If txtYearR404.Visible And txtYearR404.Enabled Then
               txtYearR404.SetFocus
            End If
'==========================================================
       Case "ACCR405"
            fraCondition.Visible = True
            fraACCR405.Visible = True
            Call SetPostion(fraACCR405)
            mLock.UnlockUI
            txtYearR405.Text = gUser.Default_Budget_Year
            
            If txtYearR405.Visible And txtYearR405.Enabled Then
               txtYearR405.SetFocus
            End If
'==========================================================
       Case "ACCR406"
            fraCondition.Visible = True
            fraACCR406.Visible = True
            Call SetPostion(fraACCR406)
            mLock.UnlockUI
            Label62.Visible = True
            cboDataGroup(0).Visible = True
            cboDataGroup(0).listindex = 0
            
            txtYearR406.Text = gUser.Default_Budget_Year
            
            If txtYearR406.Visible And txtYearR406.Enabled Then
               txtYearR406.SetFocus
            End If
'==========================================================
      Case "ACCR407", "ACCR417"
            fraCondition.Visible = True
            fraACCR407.Visible = True
            Call SetPostion(fraACCR407)
            mLock.UnlockUI
            Label63.Visible = True
            cboDataGroup(1).Visible = True
            cboDataGroup(1).listindex = 0
            
            If mCurent_key_Report = "ACCR417" Then
                If LoadCboSurveyType(cboOffeq(1), mOffTypeData, True, False) Then loadCboEqPass(1) = True
            Else
               If LoadCboOffEqType(cboOffeq(1), mOffTypeData, True, False) Then loadCboEqPass(1) = True
            End If
            
            If loadCboEqPass(1) Then cboOffeq(1).Text = "ทั้งหมด"
            txtYearR407.Text = gUser.Default_Budget_Year
            
            If txtYearR407.Visible And txtYearR407.Enabled Then
               txtYearR407.SetFocus
            End If
'==========================================================
      Case "ACCR408"
            fraCondition.Visible = True
            fraACCR408.Visible = True
            Label64.Visible = True
            cboDataGroup(2).Visible = True
            cboDataGroup(2).listindex = 0
            Call SetPostion(fraACCR408)
            mLock.UnlockUI
            If loadCboBdPass(1) Then cboBuildtype(1).listindex = cboBuildtype(1).ListCount - 1
            
            txtYearR408.Text = gUser.Default_Budget_Year
            
            If txtYearR408.Visible And txtYearR408.Enabled Then
               txtYearR408.SetFocus
            End If
'==========================================================
       Case "ACCR409"
            fraCondition.Visible = True
            fraACCR406.Visible = True
            Call SetPostion(fraACCR406)
            mLock.UnlockUI
            Label62.Visible = False
            cboDataGroup(0).Visible = False
            
            txtYearR406.Text = gUser.Default_Budget_Year
            
            If txtYearR406.Visible And txtYearR406.Enabled Then
               txtYearR406.SetFocus
            End If
'==========================================================
      Case "ACCR410", "ACCR418"
            fraCondition.Visible = True
            fraACCR407.Visible = True
            Call SetPostion(fraACCR407)
            mLock.UnlockUI
            Label63.Visible = False
            cboDataGroup(1).Visible = False
            
            If mCurent_key_Report = "ACCR418" Then
                If LoadCboSurveyType(cboOffeq(1), mOffTypeData, True, False) Then loadCboEqPass(1) = True
            Else
               If LoadCboOffEqType(cboOffeq(1), mOffTypeData, True, False) Then loadCboEqPass(1) = True
            End If
            
            If loadCboEqPass(1) Then cboOffeq(1).Text = "ทั้งหมด"
            
            txtYearR407.Text = gUser.Default_Budget_Year
            
            If txtYearR407.Visible And txtYearR407.Enabled Then
               txtYearR407.SetFocus
            End If
            
'==========================================================
      Case "ACCR411", "ACCR423", "ACCR424"
            fraCondition.Visible = True
            fraACCR408.Visible = True
            Label64.Visible = False
            cboDataGroup(2).Visible = False
            Call SetPostion(fraACCR408)
            mLock.UnlockUI
            
            If loadCboBdPass(1) Then cboBuildtype(1).listindex = cboBuildtype(1).ListCount - 1

            txtYearR408.Text = gUser.Default_Budget_Year
            
            If txtYearR408.Visible And txtYearR408.Enabled Then
               txtYearR408.SetFocus
            End If
'==========================================================
      Case "ACCR412"
            fraCondition.Visible = True
            fraACCR412.Visible = True
            Call SetPostion(fraACCR412)
            mLock.UnlockUI
            
            txtYearR412.Text = gUser.Default_Budget_Year
            
            If txtYearR412.Visible And txtYearR412.Enabled Then
               txtYearR412.SetFocus
            End If
'==========================================================
      Case "ACCR413"
            fraCondition.Visible = True
            fraACCR413.Visible = True
            Call SetPostion(fraACCR413)
            optOffEq.value = True
            optSurvey.value = False
            mLock.UnlockUI
            
            If loadCboEqPass(2) Then cboOffeq(2).Text = "ทั้งหมด"
            If cboOffeq(2).Visible And cboOffeq(2).Enabled Then
               cboOffeq(2).SetFocus
            End If
'==========================================================
      Case "ACCR419", "ACCR421"
            fraCondition.Visible = True
            fraACCR419.Visible = True
            Call SetPostion(fraACCR419)
            mLock.UnlockUI
            
            txtBudgetYear(0).Text = gUser.Default_Budget_Year
            If txtBudgetYear(0).Visible And txtBudgetYear(0).Enabled Then
               txtBudgetYear(0).SetFocus
            End If
            
            txtAssetOffEqCode(0).Enabled = False
            cmdAssetOffEq(0).Enabled = False
                  
            Select Case mCurent_key_Report
               Case "ACCR419"
                  mEqProductType = OFFICE
                  lblR419(5).Visible = True
                  cboEqAssetType(0).Visible = True
                  cboEqAssetType(0).listindex = 0
'                  lblAssetOffEq(0).Visible = True
'                  txtAssetOffEqCode(0).Visible = True
'                  cmdAssetOffEq(0).Visible = True
'                  txtAssetOffEqName(0).Visible = True
'                  txtAssetOffEqCode(0).Enabled = False
'                  cmdAssetOffEq(0).Enabled = False
                         
               Case "ACCR421"
                  mEqProductType = SURVEY
                  lblR419(5).Visible = False
                  cboEqAssetType(0).Visible = False
                  cboEqAssetType(0).listindex = -1
'                  lblAssetOffEq(0).Visible = False
'                  txtAssetOffEqCode(0).Visible = False
'                  cmdAssetOffEq(0).Visible = False
'                  txtAssetOffEqName(0).Visible = False
            End Select
             

'==========================================================
      Case "ACCR420", "ACCR422"
            fraCondition.Visible = True
            fraACCR420.Visible = True
            Call SetPostion(fraACCR420)
            mLock.UnlockUI
            
            txtBudgetYear(1).Text = gUser.Default_Budget_Year
            If txtBudgetYear(1).Visible And txtBudgetYear(1).Enabled Then
               txtBudgetYear(1).SetFocus
            End If
            
            txtAssetOffEqCode(1).Enabled = False
            cmdAssetOffEq(1).Enabled = False
            
            Select Case mCurent_key_Report
               Case "ACCR420"
                  mEqProductType = OFFICE
                  lblR420(10).Visible = True
                  cboEqAssetType(1).Visible = True
                  cboEqAssetType(1).listindex = 0
'                  lblAssetOffEq(1).Visible = True
'                  txtAssetOffEqCode(1).Visible = True
'                  cmdAssetOffEq(1).Visible = True
'                  txtAssetOffEqName(1).Visible = True
'                  txtAssetOffEqCode(1).Enabled = False
'                  cmdAssetOffEq(1).Enabled = False
                  
               Case "ACCR422"
                  mEqProductType = SURVEY
                  lblR420(10).Visible = False
                  cboEqAssetType(1).Visible = False
                  cboEqAssetType(1).listindex = -1
'                  lblAssetOffEq(1).Visible = False
'                  txtAssetOffEqCode(1).Visible = False
'                  cmdAssetOffEq(1).Visible = False
'                  txtAssetOffEqName(1).Visible = False
            End Select
            
'==========================================================
         Case Else
         mLock.UnlockUI
         chkToFile.value = CHK_FALSE
         mLock.lockUI
         chkToFile.Enabled = False
         cmdToFile.Enabled = False
         cmdPreview.Enabled = False
         cmdPrint.Enabled = False
         txtToFile.Text = ""
         txtToFile.Locked = True
         
      End Select
      
      Call SetCtrlProperty(chkToFile, tabIndex)
      Call SetCtrlProperty(cmdToFile, tabIndex)
      Call SetCtrlProperty(cmdPrint, tabIndex)
      Call SetCtrlProperty(cmdPreview, tabIndex)
      Call SetCtrlProperty(cmdEnd, tabIndex)

   If fraCondition.Visible = True Then
      FlagSelectRpt = True
      chkToFile.Enabled = True
      chkToFile.value = CHK_FALSE
      txtToFile.Text = ""
      txtToFile.Locked = True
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
Dim i As Long
Dim ORG_ID As Long
Dim Accr401month As String
Dim Accr402month As String
Dim Accr2402month As String
Dim month_fr As String
Dim month_to As String
Dim sTask As String
Dim sFromNo As String
Dim sToNo As String
Dim sAssetType As String

Dim cboEqData As String
Dim cboBdData As String

   ProcessReport = False
   Load frmPreview
   cboEqData = ""
   cboBdData = ""
   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
'************************  EMSF101  ******************************************


'************************  EMSR101  ******************************************

         Case "ACCR401", "ACCR414"
         If mCurent_key_Report = "ACCR401" Then
           Set rpt = New clsRptACCR401
         Else
           Set rpt = New clsRptACCR414
         End If
         Call rpt.AddParam(mskMechCode(0).Text, "EQ_TYPE_CODE_FROM")
         Call rpt.AddParam(mskMechCode(1).Text, "EQ_TYPE_CODE_TO")
         Call rpt.AddParam(txtYearR401.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cboMonthR401(0), Accr401month)
         Call rpt.AddParam(Accr401month, "MONTH_FROM")
         Call GetIndexOfCboBudgetMonth(cboMonthR401(1), Accr401month)
         Call rpt.AddParam(Accr401month, "MONTH_TO")
         Call rpt.AddParam(txtMechName(0).Text, "TEXT_FROM")
         Call rpt.AddParam(txtMechName(1).Text, "TEXT_TO")
         
         If optRent1.value Then
            Call rpt.AddParam(optRent1.Caption, "TEXT_OPT1")
            Call rpt.AddParam("", "TEXT_OPT2")
            Call rpt.AddParam("", "TEXT_OPT3")
         ElseIf optRent2.value Then
            Call rpt.AddParam("", "TEXT_OPT1")
            Call rpt.AddParam(optRent2.Caption, "TEXT_OPT2")
            Call rpt.AddParam("", "TEXT_OPT3")
           ElseIf optRent3.value Then
            Call rpt.AddParam("", "TEXT_OPT1")
            Call rpt.AddParam("", "TEXT_OPT2")
            Call rpt.AddParam(optRent3.Caption, "TEXT_OPT3")
         End If
         

   
         
         
         If cboTask.listindex > -1 Then
               Select Case cboTask.listindex
                  Case 1
                     sTask = "C"
                  Case 2
                     sTask = "M"
                  Case 3
                     sTask = "S"
               End Select
               Call rpt.AddParam(sTask, "ORG_TASK")
         Else
            Call rpt.AddParam("", "ORG_TASK")
         End If
         
            If optRent1.value = True Then
            Call rpt.AddParam("Y", "RENT_COND_CODE")
            ElseIf optRent2.value = True Then
            Call rpt.AddParam("N", "RENT_COND_CODE")
            ElseIf optRent3.value = True Then
            Call rpt.AddParam("", "RENT_COND_CODE")
            End If
         '============================================
         
         Case "ACCR402", "ACCR415"
         If mCurent_key_Report = "ACCR402" Then
           Set rpt = New clsRptACCR402
         Else
           Set rpt = New clsRptACCR415
         End If
         
         Call rpt.AddParam(txtYearR402.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cboMonthR402, Accr402month)
         Call rpt.AddParam(Accr402month, "MONTH_FROM")
         Call GetIndexOfCboBudgetMonth(cboMonth2R402, Accr2402month)
         Call rpt.AddParam(Accr2402month, "MONTH_TO")
         Call rpt.AddParam(Unformat_Org(mskOrgID(0).Text), "ORG_FULLCODE_FROM")
         Call rpt.AddParam(Unformat_Org(mskOrgID(1).Text), "ORG_FULLCODE_TO")
         Call rpt.AddParam(txtOrgName(0).Text, "ORG_NAME_FROM")
         Call rpt.AddParam(txtOrgName(1).Text, "ORG_NAME_TO")
         Call rpt.AddParam(mskMechCode(4).Text, "EQ_TYPE_CODE_FROM")
         Call rpt.AddParam(mskMechCode(5).Text, "EQ_TYPE_CODE_TO")
         Call rpt.AddParam(mskDate(0).Text, "RECEIPT_DATE_FROM")
         Call rpt.AddParam(mskDate(1).Text, "RECEIPT_DATE_TO")
         Call rpt.AddParam(mskDate(2).Text, "DISPOSAL_DATE_FROM")
         Call rpt.AddParam(mskDate(3).Text, "DISPOSAL_DATE_TO")
         Call rpt.AddParam(mskDoh_id(0).Text, "DOH_NO")
         Call rpt.AddParam("F", "BUDGET_EQUIP_TYPE")
         
         '============================================
         Case "ACCR403"
         Set rpt = New clsRptACCR403
         
         Dim sType As String
         Dim deprecFlag As String
         
         cboEqData = ""
         If loadCboEqPass(0) And cboOffeq(0).Text <> TEXT_CBO_STATUS_FOR_ALL Then
            cboEqData = mOffTypeData(cboOffeq(0).listindex).id
         End If
         
         deprecFlag = ""
         Select Case cboDeprecFlag.listindex
            Case 1: deprecFlag = "Y"
            Case 2: deprecFlag = "N"
         End Select
         
         Call rpt.AddParam(cboEqData, "OFF_EQ_TYPE_ID")
         Call rpt.AddParam(cboOffeq(0).Text, "EQ_NAME")
         Call rpt.AddParam(txtYearR403.Text, "BUDGET_YEAR")

         If cboIntangible.Text = "สินทรัพย์ไม่มีตัวตน" Then
            sType = "Y"
         Else
            sType = "N"
         End If
         Call rpt.AddParam(sType, "INTANGIBLE_FLAG")
         Call rpt.AddParam(deprecFlag, "DEPREC_FLAG")
         Call rpt.AddParam(cboDeprecFlag.Text, "DEPREC_FLAG_NAME")
         Call GetIndexOfCboBudgetMonth(cbomonth(0), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(0), month_fr)
         Call rpt.AddParam(month_fr, "MONTH_FROM")
         Call GetIndexOfCboBudgetMonth(cbomonth(1), month_to)
         Call rpt.AddParam(month_to, "MONTH_TO")
         
         sFromNo = txt_HEqNo_Accr403.Text & "-" & txtEq_no_fr_Accr403.Text
         sToNo = txt_HEqNo2_Accr403.Text & "-" & txtEq_no_to_Accr403.Text
         If txtEq_no_fr_Accr403.Text = "" Then sFromNo = ""
         If txtEq_no_to_Accr403.Text = "" Then sToNo = ""
         Call rpt.AddParam(sFromNo, "OFF_EQ_NO_FROM")
         Call rpt.AddParam(sToNo, "OFF_EQ_NO_TO")
         Call rpt.AddParam(mskDate(4).Text, "RECEIVE_DATE_FROM")
         Call rpt.AddParam(mskDate(5).Text, "RECEIVE_DATE_TO")
         Call rpt.AddParam(mskDate(6).Text, "DISPOSAL_DATE_FROM")
         Call rpt.AddParam(mskDate(7).Text, "DISPOSAL_DATE_TO")
         
         
         '============================================
         Case "ACCR404"
         Set rpt = New clsRptACCR404
         
         If loadCboBdPass(0) Then cboBdData = mOffTypeData2(cboBuildtype(0).listindex).id
         Call rpt.AddParam(cboBdData, "BUILD_TYPE_ID")
         If loadCboBdPass(0) Then cboBdData = cboBuildtype(0).Text
         Call rpt.AddParam(cboBdData, "BUILD_TYPE_NAME")
         
         Call rpt.AddParam(txtYearR404.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cbomonth(2), month_fr)
         Call rpt.AddParam(month_fr, "MONTH_FROM")
         Call GetIndexOfCboBudgetMonth(cbomonth(3), month_to)
         Call rpt.AddParam(month_to, "MONTH_TO")
         Call rpt.AddParam(Trim$(txtEq_no_fr_Accr404.Text), "BUILD_NO_FROM")
         Call rpt.AddParam(Trim$(txtEq_no_to_Accr404.Text), "BUILD_NO_TO")
         
         '============================================
         
         Case "ACCR405"
         Set rpt = New clsRptACCR405
         Call rpt.AddParam(txtYearR405.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cbomonth(4), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(8), month_to)
         Call rpt.AddParam(month_fr, "MONTH_FR")
         Call rpt.AddParam(month_to, "MONTH_TO")

         '============================================
         
         Case "ACCR406"
         Set rpt = New clsRptACCR406
         Call rpt.AddParam(txtYearR406.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cbomonth(5), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(9), month_to)
         Call rpt.AddParam(month_fr, "MONTH_FROM")
         Call rpt.AddParam(month_to, "MONTH_TO")
         Call rpt.AddParam(mskMechCode(2).Text, "EQ_TYPE_CODE_FROM")
         Call rpt.AddParam(mskMechCode(3).Text, "EQ_TYPE_CODE_TO")
         Call rpt.AddParam(get_cboDataGroup(cboDataGroup(0)), "DATA_GROUP")

         '============================================
         
         Case "ACCR407"
         Set rpt = New clsRptACCR407
         
         If loadCboEqPass(1) Then cboEqData = mOffTypeData(cboOffeq(1).listindex).id
         Call rpt.AddParam(cboEqData, "OFF_EQ_TYPE_ID")
         If loadCboEqPass(1) Then cboEqData = cboOffeq(1).Text
         Call rpt.AddParam(cboOffeq(1).Text, "OFF_EQ_TYPE_NAME")
         
         Call rpt.AddParam(txtYearR407.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cbomonth(6), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(10), month_to)
         Call rpt.AddParam(month_fr, "MONTH_FROM")
         Call rpt.AddParam(month_to, "MONTH_TO")
         Call rpt.AddParam(get_cboDataGroup(cboDataGroup(1)), "DATA_GROUP")
         
         '============================================
         
         Case "ACCR408"
         Set rpt = New clsRptACCR408
         
         If loadCboBdPass(1) Then cboBdData = mOffTypeData2(cboBuildtype(1).listindex).id
         Call rpt.AddParam(cboBdData, "BUILD_TYPE_ID")
         If loadCboBdPass(1) Then cboBdData = cboBuildtype(1).Text
         Call rpt.AddParam(cboBdData, "BUILD_TYPE_NAME")
         
         Call rpt.AddParam(txtYearR408.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cbomonth(7), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(11), month_to)
         Call rpt.AddParam(month_fr, "MONTH_FROM")
         Call rpt.AddParam(month_to, "MONTH_TO")
         Call rpt.AddParam(get_cboDataGroup(cboDataGroup(2)), "DATA_GROUP")
    
         '============================================
         
         Case "ACCR409"
         Set rpt = New clsRptACCR409
         Call rpt.AddParam(txtYearR406.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cbomonth(5), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(9), month_to)
         Call rpt.AddParam(month_fr, "MONTH_FROM")
         Call rpt.AddParam(month_to, "MONTH_TO")
         Call rpt.AddParam(mskMechCode(2).Text, "EQ_TYPE_CODE_FROM")
         Call rpt.AddParam(mskMechCode(3).Text, "EQ_TYPE_CODE_TO")

         '============================================
         
         Case "ACCR410"
         Set rpt = New clsRptACCR410
         
         If loadCboEqPass(1) Then cboEqData = mOffTypeData(cboOffeq(1).listindex).id
         Call rpt.AddParam(cboEqData, "OFF_EQ_TYPE_ID")
         If loadCboEqPass(1) Then cboEqData = cboOffeq(1).Text
         Call rpt.AddParam(cboOffeq(1).Text, "OFF_EQ_TYPE_NAME")
         
         Call rpt.AddParam(txtYearR407.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cbomonth(6), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(10), month_to)
         Call rpt.AddParam(month_fr, "MONTH_FROM")
         Call rpt.AddParam(month_to, "MONTH_TO")

         '============================================
         
         Case "ACCR411"
         Set rpt = New clsRptACCR411
         
         If loadCboBdPass(1) Then cboBdData = mOffTypeData2(cboBuildtype(1).listindex).id
         Call rpt.AddParam(cboBdData, "BUILD_TYPE_ID")
         If loadCboBdPass(1) Then cboBdData = cboBuildtype(1).Text
         Call rpt.AddParam(cboBdData, "BUILD_TYPE_NAME")
         
         Call rpt.AddParam(txtYearR408.Text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cbomonth(7), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(11), month_to)
         Call rpt.AddParam(month_fr, "MONTH_FROM")
         Call rpt.AddParam(month_to, "MONTH_TO")

         '============================================
         
         Case "ACCR412"
         Set rpt = New clsRptACCR412
         Call rpt.AddParam(txtYearR412.Text, "BUDGET_YEAR")
         
         '============================================
         
         Case "ACCR413"
         Set rpt = New clsRptACCR413

         If optOffEq.value = True Then
            Call rpt.AddParam("C", "DATA_GROUP")
         ElseIf optSurvey.value = True Then
            Call rpt.AddParam("S", "DATA_GROUP")
         End If
         
         If cboOffeq(2).listindex >= 0 And cboOffeq(2).Text <> TEXT_CBO_STATUS_FOR_ALL Then
            Call rpt.AddParam(mOffTypeData(cboOffeq(2).listindex).id, "ASSET_TYPE_ID")
         Else
            Call rpt.AddParam("", "ASSET_TYPE_ID")
         End If
         Call rpt.AddParam(mskDate(8).Text, "REC_DATE_FR")
         Call rpt.AddParam(mskDate(9).Text, "REC_DATE_TO")
         Call rpt.AddParam(txtOffEqNoR413(0).Text, "ASSET_NO_FR")
         Call rpt.AddParam(txtOffEqNoR413(1).Text, "ASSET_NO_TO")

         '============================================
         Case "ACCR416"
         Set rpt = New clsRptACCR416
         
         Dim depFlag As String
         
         sFromNo = ""
         sToNo = ""
         cboEqData = ""
         Call GetIndexOfCboBudgetMonth(cbomonth(0), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(1), month_to)
                  
         If Trim$(txtEq_no_fr_Accr403.Text) <> "" Then
            sFromNo = txt_HEqNo_Accr403.Text & "-" & txtEq_no_fr_Accr403.Text
         End If
         
         If Trim$(txtEq_no_to_Accr403.Text) <> "" Then
            sToNo = txt_HEqNo2_Accr403.Text & "-" & txtEq_no_to_Accr403.Text
         End If
         
         If loadCboEqPass(0) And cboOffeq(0).Text <> TEXT_CBO_STATUS_FOR_ALL Then
            cboEqData = mOffTypeData(cboOffeq(0).listindex).id
         End If
         
         depFlag = ""
         Select Case cboDeprecFlag.listindex
            Case 1: depFlag = "Y"
            Case 2: depFlag = "N"
         End Select
         
         Call rpt.AddParam(txtYearR403.Text, "BUDGET_YEAR")
         Call rpt.AddParam(month_fr, "MONTH_FR")
         Call rpt.AddParam(month_to, "MONTH_TO")
         Call rpt.AddParam(cboEqData, "SURVEY_TYPE_ID")
         Call rpt.AddParam(cboOffeq(0).Text, "SURVEY_NAME")
         Call rpt.AddParam(sFromNo, "SURVEY_NO_FR")
         Call rpt.AddParam(sToNo, "SURVEY_NO_TO")
         Call rpt.AddParam(mskDate(4).Text, "REC_DATE_FR")
         Call rpt.AddParam(mskDate(5).Text, "REC_DATE_TO")
         Call rpt.AddParam(mskDate(6).Text, "DIS_DATE_FR")
         Call rpt.AddParam(mskDate(7).Text, "DIS_DATE_TO")
         Call rpt.AddParam(depFlag, "DEPREC_FLAG")
         Call rpt.AddParam(cboDeprecFlag.Text, "DEPREC_FLAG_NAME")
         
        '============================================
         
         Case "ACCR417"
         Set rpt = New clsRptACCR417
         
         cboEqData = ""
         If loadCboEqPass(1) And cboOffeq(1).Text <> TEXT_CBO_STATUS_FOR_ALL Then
            cboEqData = mOffTypeData(cboOffeq(1).listindex).id
         End If
         
         Call GetIndexOfCboBudgetMonth(cbomonth(6), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(10), month_to)
                  
         Call rpt.AddParam(txtYearR407.Text, "BUDGET_YEAR")
         Call rpt.AddParam(month_fr, "MONTH_FR")
         Call rpt.AddParam(month_to, "MONTH_TO")
         Call rpt.AddParam(cboEqData, "SURVEY_TYPE_ID")
         Call rpt.AddParam(cboOffeq(1).Text, "SURVEY_TYPE_NAME")
         Call rpt.AddParam(get_cboDataGroup(cboDataGroup(1)), "DATA_GROUP")
         
         '============================================
         
         Case "ACCR418"
         Set rpt = New clsRptACCR418
         
         If loadCboEqPass(1) And cboOffeq(1).Text <> TEXT_CBO_STATUS_FOR_ALL Then
            cboEqData = mOffTypeData(cboOffeq(1).listindex).id
         End If
         
         Call GetIndexOfCboBudgetMonth(cbomonth(6), month_fr)
         Call GetIndexOfCboBudgetMonth(cbomonth(10), month_to)
                  
         Call rpt.AddParam(txtYearR407.Text, "BUDGET_YEAR")
         Call rpt.AddParam(month_fr, "MONTH_FR")
         Call rpt.AddParam(month_to, "MONTH_TO")
         Call rpt.AddParam(cboEqData, "SURVEY_TYPE_ID")
         Call rpt.AddParam(cboOffeq(1).Text, "SURVEY_TYPE_NAME")
         
         '============================================
         
         Case "ACCR419"
            Set rpt = New clsRptACCR419
            
            sAssetType = IIf(mEqProductType = OFFICE, IIf(cboEqAssetType(0).Text = EQ_ASSET_TYPE_INTANGIBLE_DESC, EQ_ASSET_TYPE_INTANGIBLE, EQ_ASSET_TYPE_GENERAL), "")
            Call GetIndexOfCboBudgetMonth(cboBudgetMonth(0), month_fr)
            Call GetIndexOfCboBudgetMonth(cboBudgetMonth(1), month_to)
            
            Call rpt.AddParam(PRODUCT_TYPE_OFFICE, "PRODUCT_TYPE")
            Call rpt.AddParam(txtBudgetYear(0).Text, "BUDGET_YEAR")
            Call rpt.AddParam(sAssetType, "INTANGIBLE_FLAG")
            Call rpt.AddParam(month_fr, "MONTH_FR")
            Call rpt.AddParam(month_to, "MONTH_TO")
            Call rpt.AddParam(txtEqTypeCode(0).Text, "TYPE_CODE_FR")
            Call rpt.AddParam(txtEqTypeName(0).Text, "TYPE_NAME_FR")
            Call rpt.AddParam(txtEqTypeCode(1).Text, "TYPE_CODE_TO")
            Call rpt.AddParam(txtEqTypeName(1).Text, "TYPE_NAME_TO")
            Call rpt.AddParam(mAssetOffEqID, "ASSET_ID")
            Call rpt.AddParam(txtAssetOffEqCode(0).Text, "ASSET_CODE")
            Call rpt.AddParam(txtAssetOffEqName(0).Text, "ASSET_NAME")
         
         '============================================
         
         Case "ACCR420"
            Set rpt = New clsRptACCR420
            
            sAssetType = IIf(mEqProductType = OFFICE, IIf(cboEqAssetType(1).Text = EQ_ASSET_TYPE_INTANGIBLE_DESC, EQ_ASSET_TYPE_INTANGIBLE, EQ_ASSET_TYPE_GENERAL), "")
            Call GetIndexOfCboBudgetMonth(cboBudgetMonth(2), month_fr)
            Call GetIndexOfCboBudgetMonth(cboBudgetMonth(3), month_to)
            
            Call rpt.AddParam(PRODUCT_TYPE_OFFICE, "PRODUCT_TYPE")
            Call rpt.AddParam(txtBudgetYear(1).Text, "BUDGET_YEAR")
            Call rpt.AddParam(sAssetType, "INTANGIBLE_FLAG")
            Call rpt.AddParam(month_fr, "MONTH_FR")
            Call rpt.AddParam(month_to, "MONTH_TO")
            Call rpt.AddParam(txtEqTypeCode(2).Text, "TYPE_CODE_FR")
            Call rpt.AddParam(txtEqTypeName(2).Text, "TYPE_NAME_FR")
            Call rpt.AddParam(txtEqTypeCode(3).Text, "TYPE_CODE_TO")
            Call rpt.AddParam(txtEqTypeName(3).Text, "TYPE_NAME_TO")
            Call rpt.AddParam(txtEqNo.Text, "PRODUCT_NO")
            Call rpt.AddParam(DateDMY2YMD(mskDate(10).Text), "REC_DATE_FR")
            Call rpt.AddParam(DateDMY2YMD(mskDate(11).Text), "REC_DATE_TO")
            Call rpt.AddParam(DateDMY2YMD(mskDate(12).Text), "DIS_DATE_FR")
            Call rpt.AddParam(DateDMY2YMD(mskDate(13).Text), "DIS_DATE_TO")
            Call rpt.AddParam(mAssetOffEqID, "ASSET_ID")
            Call rpt.AddParam(txtAssetOffEqCode(1).Text, "ASSET_CODE")
            Call rpt.AddParam(txtAssetOffEqName(1).Text, "ASSET_NAME")
         
         '============================================
         
         Case "ACCR421"
            Set rpt = New clsRptACCR419
            
            sAssetType = ""
            Call GetIndexOfCboBudgetMonth(cboBudgetMonth(0), month_fr)
            Call GetIndexOfCboBudgetMonth(cboBudgetMonth(1), month_to)
            
            Call rpt.AddParam(PRODUCT_TYPE_SURVEY, "PRODUCT_TYPE")
            Call rpt.AddParam(txtBudgetYear(0).Text, "BUDGET_YEAR")
            Call rpt.AddParam(sAssetType, "INTANGIBLE_FLAG")
            Call rpt.AddParam(month_fr, "MONTH_FR")
            Call rpt.AddParam(month_to, "MONTH_TO")
            Call rpt.AddParam(txtEqTypeCode(0).Text, "TYPE_CODE_FR")
            Call rpt.AddParam(txtEqTypeName(0).Text, "TYPE_NAME_FR")
            Call rpt.AddParam(txtEqTypeCode(1).Text, "TYPE_CODE_TO")
            Call rpt.AddParam(txtEqTypeName(1).Text, "TYPE_NAME_TO")
            Call rpt.AddParam(mAssetOffEqID, "ASSET_ID")
            Call rpt.AddParam(txtAssetOffEqCode(0).Text, "ASSET_CODE")
            Call rpt.AddParam(txtAssetOffEqName(0).Text, "ASSET_NAME")
            
         
         '============================================
         
         Case "ACCR422"
            Set rpt = New clsRptACCR420
            
            sAssetType = ""
            Call GetIndexOfCboBudgetMonth(cboBudgetMonth(2), month_fr)
            Call GetIndexOfCboBudgetMonth(cboBudgetMonth(3), month_to)
            
            Call rpt.AddParam(PRODUCT_TYPE_SURVEY, "PRODUCT_TYPE")
            Call rpt.AddParam(txtBudgetYear(1).Text, "BUDGET_YEAR")
            Call rpt.AddParam(sAssetType, "INTANGIBLE_FLAG")
            Call rpt.AddParam(month_fr, "MONTH_FR")
            Call rpt.AddParam(month_to, "MONTH_TO")
            Call rpt.AddParam(txtEqTypeCode(2).Text, "TYPE_CODE_FR")
            Call rpt.AddParam(txtEqTypeName(2).Text, "TYPE_NAME_FR")
            Call rpt.AddParam(txtEqTypeCode(3).Text, "TYPE_CODE_TO")
            Call rpt.AddParam(txtEqTypeName(3).Text, "TYPE_NAME_TO")
            Call rpt.AddParam(txtEqNo.Text, "PRODUCT_NO")
            Call rpt.AddParam(DateDMY2YMD(mskDate(10).Text), "REC_DATE_FR")
            Call rpt.AddParam(DateDMY2YMD(mskDate(11).Text), "REC_DATE_TO")
            Call rpt.AddParam(DateDMY2YMD(mskDate(12).Text), "DIS_DATE_FR")
            Call rpt.AddParam(DateDMY2YMD(mskDate(13).Text), "DIS_DATE_TO")
            Call rpt.AddParam(mAssetOffEqID, "ASSET_ID")
            Call rpt.AddParam(txtAssetOffEqCode(1).Text, "ASSET_CODE")
            Call rpt.AddParam(txtAssetOffEqName(1).Text, "ASSET_NAME")
         '============================================
         
         Case "ACCR423"
            Set rpt = New clsRptACCR423
            
            Call rpt.AddParam(txtYearR408.Text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cbomonth(7), month_fr)
            Call GetIndexOfCboBudgetMonth(cbomonth(11), month_to)
            Call rpt.AddParam(month_fr, "MONTH_FR")
            Call rpt.AddParam(month_to, "MONTH_TO")
            
            If loadCboBdPass(1) Then cboBdData = mOffTypeData2(cboBuildtype(1).listindex).id
            Call rpt.AddParam(cboBdData, "TYPE_ID")
            If loadCboBdPass(1) Then cboBdData = cboBuildtype(1).Text
            Call rpt.AddParam(cboBdData, "TYPE_NAME")
            
         '============================================
                  Case "ACCR424"
            Set rpt = New clsRptACCR424
            
            Call rpt.AddParam(txtYearR408.Text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cbomonth(7), month_fr)
            Call GetIndexOfCboBudgetMonth(cbomonth(11), month_to)
            Call rpt.AddParam(month_fr, "MONTH_FR")
            Call rpt.AddParam(month_to, "MONTH_TO")
            
            If loadCboBdPass(1) Then cboBdData = mOffTypeData2(cboBuildtype(1).listindex).id
            Call rpt.AddParam(cboBdData, "TYPE_ID")
            If loadCboBdPass(1) Then cboBdData = cboBuildtype(1).Text
            Call rpt.AddParam(cboBdData, "TYPE_NAME")
            
         '============================================
         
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

Private Sub mskDoh_id_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDoh_id(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMechCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMechCode(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMechCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMechCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(mskMechCode(Index).Text, "รหัสประเภทเครื่องจักรกล", 2, 2, True) Then
      mLock.UnlockUI
      If mskMechCode(Index).Visible And mskMechCode(Index).Enabled Then
         mskMechCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not GetEqTypeCode_Acc(mskMechCode(Index), txtMechName(Index)) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgID_Change(Index As Integer)
On Error GoTo ErrHandle
   If mskOrgID(Index).Text <> "" Then txtOrgName(Index).Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgID_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgID(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgID_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrgID(Index)) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrgID(Index)) Then
         mskOrgID(Index).Text = mClsOrg.ORG_FULLCODE
         txtOrgName(Index).Text = mClsOrg.org_name
      Else
         mskOrgID(Index).Text = gConstOrgFormat
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgID_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optOffEq_Click()

    If optOffEq.value = True Then
        cboOffeq(2).Clear
        If LoadCboOffEqType(cboOffeq(2), mOffTypeData, True, False) Then loadCboEqPass(2) = True
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optOffEq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optSurvey_Click()
    If optSurvey.value = True Then
        cboOffeq(2).Clear
        If LoadCboSurveyType(cboOffeq(2), mOffTypeData, True, False) Then loadCboEqPass(2) = True
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optSurvey_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
   If Not mLock.lockUI Then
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

Private Function validate_cboBudgetEquipType(ByVal cbo As ComboBox, ByVal isRequired As Boolean) As Boolean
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

Private Sub SetPostion(frme As VB.Frame)
On Error GoTo ErrHandle
  frme.Top = 810
  frme.left = 180
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPostion")
   Err.Raise gErrhandler.LastErrNo, "SetPostion", gErrhandler.LastErrMsg
End Sub

Private Sub SetPostion_2(frme As VB.Frame)
On Error GoTo ErrHandle
  frme.Top = 1410
  frme.left = 180
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPostion")
   Err.Raise gErrhandler.LastErrNo, "SetPostion", gErrhandler.LastErrMsg
End Sub

Private Sub cmdMech_Click(Index As Integer)
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
Dim frm As frmEMSS814
Set frm = New frmEMSS814

   frm.gCase = gConstCaseTYPE_MACHINE
   frm.gSCREEN_ID = "EMSS814"
   frm.gTITLE_NAME = "ค้นหาประเภทเครื่องจักรกล"
   
   Load frm
   frm.show vbModal
   If frm.gConfirm Then
      mskMechCode(Index).Text = frm.gEQ_TYPE_CODE
      txtMechName(Index).Text = frm.gEQ_TYPE_NAME
   End If
   

BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMech_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMechCode_Change(Index As Integer)
On Error GoTo ErrHandle

   txtMechName(Index).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMechCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim tabIndex As Integer
   tabIndex = 0
   Call SetCtrlProperty(optRent1, tabIndex)
   Call SetCtrlProperty(optRent2, tabIndex)
   Call SetCtrlProperty(optRent3, tabIndex)
   Call SetCtrlProperty(cboTask, tabIndex)
   
   'ACCR401' 'ACCR414'
   Call SetSmartTextBoxProperty(txtYearR401, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cboMonthR401(0), tabIndex)
   Call SetCtrlProperty(cboMonthR401(1), tabIndex)
   Call SetCtrlProperty(mskMechCode(0), tabIndex)
   Call SetCtrlProperty(cmdMech(0), tabIndex)
   Call SetCtrlProperty(mskMechCode(1), tabIndex)
   Call SetCtrlProperty(cmdMech(1), tabIndex)
   
   'ACCR402' 'ACCR415'
   Call SetSmartTextBoxProperty(txtYearR402, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cboMonthR402, tabIndex)
   Call SetCtrlProperty(cboMonth2R402, tabIndex)
   Call SetMskEdBoxProperty(mskOrgID(0), tabIndex, gConstOrg)
   Call SetCtrlProperty(cmdOrg(0), tabIndex)
   Call SetMskEdBoxProperty(mskOrgID(1), tabIndex, gConstOrg)
   Call SetCtrlProperty(cmdOrg(1), tabIndex)
   Call SetCtrlProperty(mskMechCode(4), tabIndex)
   Call SetCtrlProperty(cmdMech(4), tabIndex)
   Call SetCtrlProperty(mskMechCode(5), tabIndex)
   Call SetCtrlProperty(cmdMech(5), tabIndex)
   Call SetMskEdBoxProperty(mskDoh_id(0), tabIndex, gConstMachineMask9)
   Call SetCtrlProperty(cmdDoh_id(0), tabIndex)
   Call SetMskEdBoxProperty(mskDate(0), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(0), tabIndex)
   Call SetMskEdBoxProperty(mskDate(1), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(1), tabIndex)
   Call SetMskEdBoxProperty(mskDate(2), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(2), tabIndex)
   Call SetMskEdBoxProperty(mskDate(3), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(3), tabIndex)
   
   'ACCR403'
   Call SetSmartTextBoxProperty(txtYearR403, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
'   1/11/59 edit
   Call SetCtrlProperty(cboIntangible, tabIndex)
   Call SetCtrlProperty(cbomonth(0), tabIndex)
   Call SetCtrlProperty(cbomonth(1), tabIndex)
   Call SetCtrlProperty(cboOffeq(0), tabIndex)
   Call SetSmartTextBoxProperty(txtEq_no_fr_Accr403, tabIndex, , , 16)
   Call SetSmartTextBoxProperty(txtEq_no_to_Accr403, tabIndex, , , 16)
   Call SetMskEdBoxProperty(mskDate(4), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(4), tabIndex)
   Call SetMskEdBoxProperty(mskDate(5), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(5), tabIndex)
   Call SetMskEdBoxProperty(mskDate(6), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(6), tabIndex)
   Call SetMskEdBoxProperty(mskDate(7), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(7), tabIndex)

   'ACCR404'
   Call SetSmartTextBoxProperty(txtYearR404, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cbomonth(2), tabIndex)
   Call SetCtrlProperty(cbomonth(3), tabIndex)
   Call SetCtrlProperty(cboBuildtype(0), tabIndex)
   Call SetSmartTextBoxProperty(txtEq_no_fr_Accr404, tabIndex, , , 20)
   Call SetSmartTextBoxProperty(txtEq_no_to_Accr404, tabIndex, , , 20)
   
   'ACCR405'
   Call SetSmartTextBoxProperty(txtYearR405, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cbomonth(4), tabIndex)
   Call SetCtrlProperty(cbomonth(8), tabIndex)
   
   'ACCR406'
   Call SetSmartTextBoxProperty(txtYearR406, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cbomonth(5), tabIndex)
   Call SetCtrlProperty(cbomonth(9), tabIndex)
   Call SetCtrlProperty(mskMechCode(2), tabIndex)
   Call SetCtrlProperty(cmdMech(2), tabIndex)
   Call SetCtrlProperty(mskMechCode(3), tabIndex)
   Call SetCtrlProperty(cmdMech(3), tabIndex)
   Call SetCtrlProperty(cboDataGroup(0), tabIndex)
   
   'ACCR407', 'ACCR410', 'ACCR417', 'ACCR418'
   Call SetSmartTextBoxProperty(txtYearR407, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cbomonth(6), tabIndex)
   Call SetCtrlProperty(cbomonth(10), tabIndex)
   Call SetCtrlProperty(cboOffeq(1), tabIndex)
   Call SetCtrlProperty(cboDataGroup(1), tabIndex)
   
   'ACCR408'
   Call SetSmartTextBoxProperty(txtYearR408, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cbomonth(7), tabIndex)
   Call SetCtrlProperty(cbomonth(11), tabIndex)
   Call SetCtrlProperty(cboBuildtype(1), tabIndex)
   Call SetCtrlProperty(cboDataGroup(2), tabIndex)
   
   'ACCR412'
   Call SetSmartTextBoxProperty(txtYearR412, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   
   'ACCR412'
   Call SetCtrlProperty(cboOffeq(0), tabIndex)
   Call SetMskEdBoxProperty(mskDate(8), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(8), tabIndex)
   Call SetMskEdBoxProperty(mskDate(9), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(9), tabIndex)
   Call SetSmartTextBoxProperty(txtOffEqNoR413(0), tabIndex, , eNormal, 20)
   Call SetSmartTextBoxProperty(txtOffEqNoR413(1), tabIndex, , eNormal, 20)

   'ACCR419', 'ACCR421'
   Call SetSmartTextBoxProperty(txtBudgetYear(0), tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cboBudgetMonth(0), tabIndex)
   Call SetCtrlProperty(cboBudgetMonth(1), tabIndex)
   Call SetSmartTextBoxProperty(txtEqTypeCode(0), tabIndex, , eNormal, 4)
   Call SetCtrlProperty(cmdEqType(0), tabIndex)
   Call SetSmartTextBoxProperty(txtEqTypeName(0), tabIndex, True)
   Call SetSmartTextBoxProperty(txtEqTypeCode(1), tabIndex, , eNormal, 4)
   Call SetCtrlProperty(cmdEqType(1), tabIndex)
   Call SetSmartTextBoxProperty(txtEqTypeName(1), tabIndex, True)
   Call SetSmartTextBoxProperty(txtAssetOffEqCode(0), tabIndex, , eNormal, 3)
   Call SetCtrlProperty(cmdAssetOffEq(0), tabIndex)
   
   'ACCR420', 'ACCR422'
   Call SetSmartTextBoxProperty(txtBudgetYear(1), tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
   Call SetCtrlProperty(cboBudgetMonth(2), tabIndex)
   Call SetCtrlProperty(cboBudgetMonth(3), tabIndex)
   Call SetCtrlProperty(txtEqTypeCode(2), tabIndex)
   Call SetSmartTextBoxProperty(txtEqTypeCode(2), tabIndex, , eNormal, 4)
   Call SetCtrlProperty(cmdEqType(2), tabIndex)
   Call SetSmartTextBoxProperty(txtEqTypeName(2), tabIndex, True)
   Call SetCtrlProperty(txtEqTypeCode(3), tabIndex)
   Call SetSmartTextBoxProperty(txtEqTypeCode(3), tabIndex, , eNormal, 4)
   Call SetCtrlProperty(cmdEqType(3), tabIndex)
   Call SetSmartTextBoxProperty(txtEqTypeName(3), tabIndex, True)
   Call SetMskEdBoxProperty(mskDate(10), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(10), tabIndex)
   Call SetMskEdBoxProperty(mskDate(11), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(11), tabIndex)
   Call SetMskEdBoxProperty(mskDate(12), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(12), tabIndex)
   Call SetMskEdBoxProperty(mskDate(13), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(13), tabIndex)
   Call SetSmartTextBoxProperty(txtEqNo, tabIndex, , eNormal, 20)
   Call SetSmartTextBoxProperty(txtAssetOffEqCode(1), tabIndex, , eNormal, 3)
   Call SetCtrlProperty(cmdAssetOffEq(1), tabIndex)

   'Other'
   Call SetCtrlProperty(chkToFile, tabIndex)
   Call SetCtrlProperty(txtToFile, tabIndex)
   Call SetCtrlProperty(cmdToFile, tabIndex)
   Call SetCtrlProperty(cmdPrint, tabIndex)
   Call SetCtrlProperty(cmdPreview, tabIndex)
   Call SetCtrlProperty(cmdEnd, tabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function get_cboDataGroup(ByVal cbo As ComboBox) As String
On Error GoTo ErrHandle
   Select Case cbo.listindex
      Case 0: get_cboDataGroup = "A"
      Case 1: get_cboDataGroup = "I"
      Case 2: get_cboDataGroup = "D"
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "get_cboDataGroup")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub txtAssetOffEqCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   txtAssetOffEqName(Index).Text = ""
   mAssetOffEqID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetOffEqCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetOffEqCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtAssetOffEqCode(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetOffEqCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetOffEqCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtAssetOffEqCode(Index).Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblAssetOffEq(Index).Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAssetOffEqCode(Index).Enabled And txtAssetOffEqCode(Index).Visible Then
         txtAssetOffEqCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mEqProductType = OFFICE Then  'Report ACCR419,  ACCR420
        If Not SearchAssetOffEq(Index) Then
           mLock.UnlockUI
           If txtAssetOffEqCode(Index).Enabled And txtAssetOffEqCode(Index).Visible Then
              txtAssetOffEqCode(Index).SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
        
   Else 'Report ACCR421,  ACCR422
        If Not SearchAssetSurvey(Index) Then
           mLock.UnlockUI
           If txtAssetOffEqCode(Index).Enabled And txtAssetOffEqCode(Index).Visible Then
              txtAssetOffEqCode(Index).SetFocus
           End If
           GoTo BEFORE_EXIT
        End If
    End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetOffEqCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_Change(Index As Integer)
On Error GoTo ErrHandle

   txtEqTypeCode(Index).id = Empty
   txtEqTypeName(Index).Text = Empty
   
   If Index = 0 Then
        txtAssetOffEqCode(0).Text = ""
        mAssetOffEqID = ""
        txtAssetOffEqName(0).Text = ""
        txtAssetOffEqCode(0).Enabled = False
        cmdAssetOffEq(0).Enabled = False
        txtAssetOffEqCode(1).Text = ""
        txtAssetOffEqCode(1).id = ""
        txtAssetOffEqName(1).Text = ""
        txtAssetOffEqCode(1).Enabled = False
        cmdAssetOffEq(1).Enabled = False
   ElseIf Index = 2 Then
        txtAssetOffEqCode(1).Text = ""
        mAssetOffEqID = ""
        txtAssetOffEqName(1).Text = ""
        txtAssetOffEqCode(1).Enabled = False
        cmdAssetOffEq(1).Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEqTypeCode(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtEqTypeCode(Index).Text, "รหัสประเภทครุภัณฑ์", 1, 4, True) Then
      mLock.UnlockUI
      If txtEqTypeCode(Index).Visible And txtEqTypeCode(Index).Enabled Then
         txtEqTypeCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not GetEqType(mEqProductType, txtEqTypeCode(Index), txtEqTypeName(Index)) Then GoTo BEFORE_EXIT
   If Index = 0 Then
        txtAssetOffEqCode(0).Enabled = True
        cmdAssetOffEq(0).Enabled = True
   ElseIf Index = 2 Then
        txtAssetOffEqCode(1).Enabled = True
        cmdAssetOffEq(1).Enabled = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SearchAssetOffEq(Index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
    
   Dim strAssetOffEqCode As String
   Dim strOffTypeFr As String
   Dim strOffTypeTo As String
   Dim strUseFlag As String
   
   Dim rowCount As Integer
   Dim data(8) As String
   Dim tmp() As String
   Dim pData() As String
   Dim i, j As Long
   
   SearchAssetOffEq = False
   
   strServiceName = "A4_SrhAssetOffEq"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   'Set Condition
   strAssetOffEqCode = Trim$(txtAssetOffEqCode(Index).Text)
   strUseFlag = FLAG_Y
   If Index = 0 Then
        strOffTypeFr = Trim$(txtEqTypeCode(0).Text)
        strOffTypeTo = Trim$(txtEqTypeCode(1).Text)
   Else
        strOffTypeFr = Trim$(txtEqTypeCode(2).Text)
        strOffTypeTo = Trim$(txtEqTypeCode(3).Text)
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "ASSET_OFF_EQ_CODE_FROM", strAssetOffEqCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_TYPE_FR", strOffTypeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_TYPE_TO", strOffTypeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USE_FLAG", strUseFlag) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, lblAssetOffEq(Index).Caption) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   data(1) = SASDGetValue(gSaSc, lngSout, "OFF_EQ_TYPE_CODE")
   data(2) = SASDGetValue(gSaSc, lngSout, "OFF_EQ_TYPE_NAME")
   data(3) = SASDGetValue(gSaSc, lngSout, "ASSET_OFF_EQ_CODE")
   data(4) = SASDGetValue(gSaSc, lngSout, "ASSET_OFF_EQ_NAME")
   data(5) = SASDGetValue(gSaSc, lngSout, "ASSET_USEFUL_LIFE")
   data(6) = SASDGetValue(gSaSc, lngSout, "UNIT_SHORT_NAME")
   data(7) = SASDGetValue(gSaSc, lngSout, "USE_FLAG")
   data(8) = SASDGetValue(gSaSc, lngSout, "ASSET_OFF_EQ_ID")
   
   If rowCount > 1 Then
        ReDim tmp(rowCount) As String
        ReDim pData(8, rowCount) As String
        Dim a As Double
        a = 0
        If CompareDouble(a, 0) Then
        End If
        a = TruncDouble(615651.849881892, 2)
        For i = 1 To 8
            tmp = Split(data(i), "|")
            For j = 0 To rowCount - 1
                pData(i - 1, j) = tmp(j)
            Next
        Next
        
        Dim frmAssetOffEq As frmACCS425s
        
        Set frmAssetOffEq = New frmACCS425s
        Load frmAssetOffEq
        frmAssetOffEq.P_DATA(rowCount) = pData
        frmAssetOffEq.show vbModal
        
        If Not frmAssetOffEq.P_SELECTED Then
           GoTo BEFORE_EXIT
        End If
        
        txtAssetOffEqCode(Index).Text = frmAssetOffEq.P_ASSET_OFF_EQ_CODE
        txtAssetOffEqName(Index).Text = frmAssetOffEq.P_ASSET_OFF_EQ_NAME
        mAssetOffEqID = frmAssetOffEq.P_ASSET_OFF_EQ_ID
   Else
        txtAssetOffEqCode(Index).Text = GetDataSinglePipe(data(3))
        txtAssetOffEqName(Index).Text = GetDataSinglePipe(data(4))
        mAssetOffEqID = GetDataSinglePipe(data(8))
   End If
   
   SearchAssetOffEq = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchAssetOffEq")
   Err.Raise gErrhandler.LastErrNo, "SearchAssetOffEq", gErrhandler.LastErrMsg
End Function

Private Function SearchAssetSurvey(Index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
    
   Dim strAssetSurveyCode As String
   Dim strUseFlag As String
   
   Dim rowCount As Integer
   Dim data(8) As String
   Dim tmp() As String
   Dim pData() As String
   Dim i, j As Long
   
   SearchAssetSurvey = False
   
   strServiceName = "A4_LstAssetSurvey"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strAssetSurveyCode = Trim$(txtAssetOffEqCode(Index).Text)
   strUseFlag = FLAG_Y
   
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_CODE_FR", strAssetSurveyCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USE_FLAG", strUseFlag) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, lblAssetOffEq(1).Caption) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   data(1) = SASDGetValue(gSaSc, lngSout, "SURVEY_TYPE_CODE")
   data(2) = SASDGetValue(gSaSc, lngSout, "SURVEY_TYPE_NAME")
   data(3) = SASDGetValue(gSaSc, lngSout, "ASSET_SURVEY_CODE")
   data(4) = SASDGetValue(gSaSc, lngSout, "ASSET_SURVEY_NAME")
   data(5) = SASDGetValue(gSaSc, lngSout, "USEFUL_LIFE")
   data(6) = SASDGetValue(gSaSc, lngSout, "UNIT_NAME")
   data(7) = SASDGetValue(gSaSc, lngSout, "USE_FLAG")
   data(8) = SASDGetValue(gSaSc, lngSout, "ASSET_SURVEY_ID")
   
   If rowCount > 1 Then
        ReDim tmp(rowCount) As String
        ReDim pData(8, rowCount) As String
        Dim a As Double
        a = 0
        If CompareDouble(a, 0) Then
        End If
        a = TruncDouble(615651.849881892, 2)
        For i = 1 To 8
            tmp = Split(data(i), "|")
            For j = 0 To rowCount - 1
                pData(i - 1, j) = tmp(j)
            Next
        Next
        
        Dim frmAssetSurvey As frmACCS422s
        
        Set frmAssetSurvey = New frmACCS422s
        Load frmAssetSurvey
        frmAssetSurvey.P_DATA(rowCount) = pData
        frmAssetSurvey.show vbModal
        
        If Not frmAssetSurvey.P_SELECTED Then
           GoTo BEFORE_EXIT
        End If
        
        txtAssetOffEqCode(Index).Text = frmAssetSurvey.P_SURVEY_TYPE_CODE
        txtAssetOffEqName(Index).Text = frmAssetSurvey.P_SURVEY_TYPE_NAME
        mAssetOffEqID = frmAssetSurvey.P_ASSET_SURVEY_ID
        
   Else
        txtAssetOffEqCode(Index).Text = GetDataSinglePipe(data(3))
        txtAssetOffEqName(Index).Text = GetDataSinglePipe(data(4))
        mAssetOffEqID = GetDataSinglePipe(data(8))
   End If
   
   SearchAssetSurvey = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchAssetSurvey")
   Err.Raise gErrhandler.LastErrNo, "SearchAssetSurvey", gErrhandler.LastErrMsg
End Function
