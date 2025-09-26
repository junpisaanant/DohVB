VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS614 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7305
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7305
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7035
      Left            =   30
      TabIndex        =   43
      Top             =   30
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เงื่อนไขการออกรายงาน"
         Height          =   5730
         Left            =   6120
         TabIndex        =   44
         Top             =   555
         Width           =   5235
         Begin VB.Frame Frame3 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   0  'None
            Height          =   3495
            Left            =   90
            TabIndex        =   45
            Top             =   960
            Visible         =   0   'False
            Width           =   5055
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   7
               Left            =   4630
               Style           =   1  'Graphical
               TabIndex        =   83
               Top             =   1320
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   6
               Left            =   2700
               Style           =   1  'Graphical
               TabIndex        =   81
               Top             =   1320
               Width           =   375
            End
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   300
               Index           =   5
               Left            =   2415
               TabIndex        =   6
               Top             =   2130
               Width           =   315
            End
            Begin EMS.SmartTextBox txtyear 
               Height          =   315
               Index           =   0
               Left            =   1650
               TabIndex        =   2
               Top             =   930
               Width           =   825
               _ExtentX        =   1455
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
            Begin VB.ComboBox cbotype 
               Height          =   315
               Left            =   1650
               Style           =   2  'Dropdown List
               TabIndex        =   1
               Top             =   540
               Width           =   2835
            End
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   300
               Index           =   0
               Left            =   2415
               TabIndex        =   4
               Top             =   1710
               Width           =   315
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   0
               Left            =   2760
               TabIndex        =   50
               TabStop         =   0   'False
               Top             =   1710
               Width           =   2295
               _ExtentX        =   4048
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
            Begin MSMask.MaskEdBox mskOrgId 
               Height          =   300
               Index           =   0
               Left            =   1650
               TabIndex        =   3
               Top             =   1710
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   5
               Left            =   2760
               TabIndex        =   62
               TabStop         =   0   'False
               Top             =   2130
               Width           =   2295
               _ExtentX        =   4048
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
            Begin MSMask.MaskEdBox mskOrgId 
               Height          =   300
               Index           =   5
               Left            =   1650
               TabIndex        =   5
               Top             =   2130
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   6
               Left            =   1650
               TabIndex        =   82
               Top             =   1320
               Width           =   1035
               _ExtentX        =   1826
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
               Left            =   3580
               TabIndex        =   84
               Top             =   1320
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               AllowPrompt     =   -1  'True
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Index           =   7
               Left            =   3070
               TabIndex        =   80
               Top             =   1350
               Width           =   435
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   2
               Left            =   1425
               TabIndex        =   63
               Top             =   2130
               Width           =   180
            End
            Begin VB.Label lbltype 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภทการขอซื้อ/จ้าง"
               ForeColor       =   &H00FF0000&
               Height          =   285
               Left            =   90
               TabIndex        =   57
               Top             =   600
               Width           =   1515
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสศูนย์ฯ จาก"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   570
               TabIndex        =   49
               Top             =   1710
               Width           =   1035
            End
            Begin VB.Label lblyear1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   630
               TabIndex        =   48
               Top             =   990
               Width           =   975
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00000000&
               Height          =   255
               Index           =   6
               Left            =   1170
               TabIndex        =   46
               Top             =   1350
               Width           =   435
            End
         End
         Begin VB.Frame Frame6 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   0  'None
            Height          =   2715
            Left            =   120
            TabIndex        =   64
            Top             =   600
            Visible         =   0   'False
            Width           =   4935
            Begin VB.ComboBox cboPartType 
               Height          =   315
               Left            =   1050
               Style           =   2  'Dropdown List
               TabIndex        =   26
               Top             =   2010
               Width           =   3855
            End
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   300
               Index           =   2
               Left            =   1830
               TabIndex        =   18
               Top             =   930
               Width           =   315
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   2
               Left            =   2100
               Style           =   1  'Graphical
               TabIndex        =   22
               Top             =   1650
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   3915
               Style           =   1  'Graphical
               TabIndex        =   24
               Top             =   1650
               Width           =   375
            End
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   300
               Index           =   4
               Left            =   1830
               TabIndex        =   20
               Top             =   1290
               Width           =   315
            End
            Begin EMS.SmartTextBox txtDoc_no 
               Height          =   315
               Left            =   1050
               TabIndex        =   16
               Top             =   540
               Width           =   1905
               _ExtentX        =   3360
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
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   2
               Left            =   2190
               TabIndex        =   65
               TabStop         =   0   'False
               Top             =   930
               Width           =   2715
               _ExtentX        =   4789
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
            Begin MSMask.MaskEdBox mskOrgId 
               Height          =   300
               Index           =   2
               Left            =   1050
               TabIndex        =   17
               Top             =   930
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   2
               Left            =   1050
               TabIndex        =   21
               Top             =   1650
               Width           =   1035
               _ExtentX        =   1826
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
               Left            =   2850
               TabIndex        =   23
               Top             =   1650
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               AllowPrompt     =   -1  'True
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   4
               Left            =   2190
               TabIndex        =   66
               TabStop         =   0   'False
               Top             =   1290
               Width           =   2715
               _ExtentX        =   4789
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
            Begin MSMask.MaskEdBox mskOrgId 
               Height          =   300
               Index           =   4
               Left            =   1050
               TabIndex        =   19
               Top             =   1290
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label lblPartType 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ประเภทพัสดุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   150
               TabIndex        =   25
               Top             =   2040
               Width           =   885
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสศูนย์ฯ จาก"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   0
               TabIndex        =   71
               Top             =   960
               Width           =   1035
            End
            Begin VB.Label lblDoc_no 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ฎีกา"
               Height          =   195
               Left            =   390
               TabIndex        =   70
               Top             =   600
               Width           =   645
            End
            Begin VB.Label lblDate 
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               Height          =   195
               Index           =   1
               Left            =   2580
               TabIndex        =   69
               Top             =   1695
               Width           =   195
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ตั้งแต่วันที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   315
               TabIndex        =   68
               Top             =   1665
               Width           =   720
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   855
               TabIndex        =   67
               Top             =   1320
               Width           =   180
            End
         End
         Begin VB.Frame Frame7 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   0  'None
            Height          =   2775
            Left            =   120
            TabIndex        =   72
            Top             =   1440
            Visible         =   0   'False
            Width           =   4935
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   300
               Index           =   6
               Left            =   1800
               TabIndex        =   88
               Top             =   600
               Width           =   315
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   5
               Left            =   3915
               Style           =   1  'Graphical
               TabIndex        =   32
               Top             =   1320
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   2100
               Style           =   1  'Graphical
               TabIndex        =   30
               Top             =   1320
               Width           =   375
            End
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   300
               Index           =   7
               Left            =   1800
               TabIndex        =   28
               Top             =   960
               Width           =   315
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   6
               Left            =   2160
               TabIndex        =   73
               TabStop         =   0   'False
               Top             =   600
               Width           =   2715
               _ExtentX        =   4789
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   4
               Left            =   1050
               TabIndex        =   29
               Top             =   1320
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   5
               Left            =   2850
               TabIndex        =   31
               Top             =   1320
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskOrgId 
               Height          =   300
               Index           =   6
               Left            =   1050
               TabIndex        =   89
               Top             =   600
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   7
               Left            =   2160
               TabIndex        =   74
               TabStop         =   0   'False
               Top             =   960
               Width           =   2715
               _ExtentX        =   4789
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
            Begin MSMask.MaskEdBox mskOrgId 
               Height          =   300
               Index           =   7
               Left            =   1050
               TabIndex        =   27
               Top             =   960
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสศูนย์ฯ จาก"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   0
               TabIndex        =   78
               Top             =   600
               Width           =   1035
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2580
               TabIndex        =   77
               Top             =   1320
               Width           =   180
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตั้งแต่วันที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   210
               TabIndex        =   76
               Top             =   1320
               Width           =   780
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   3
               Left            =   855
               TabIndex        =   75
               Top             =   960
               Width           =   180
            End
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   0  'None
            Height          =   2775
            Left            =   120
            TabIndex        =   51
            Top             =   480
            Visible         =   0   'False
            Width           =   4935
            Begin VB.CheckBox chkFull 
               BackColor       =   &H00C0FFFF&
               Caption         =   "แบบเต็ม"
               Height          =   255
               Left            =   2850
               TabIndex        =   87
               Top             =   560
               Width           =   1215
            End
            Begin VB.ComboBox cboReqType 
               Height          =   315
               Left            =   1050
               Style           =   2  'Dropdown List
               TabIndex        =   85
               Top             =   2010
               Width           =   1425
            End
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   300
               Index           =   3
               Left            =   1800
               TabIndex        =   11
               Top             =   1290
               Width           =   315
            End
            Begin EMS.SmartTextBox txtyear 
               Height          =   315
               Index           =   1
               Left            =   1050
               TabIndex        =   7
               Top             =   540
               Width           =   765
               _ExtentX        =   1349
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
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   0
               Left            =   2100
               Style           =   1  'Graphical
               TabIndex        =   13
               Top             =   1650
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   1
               Left            =   3915
               Style           =   1  'Graphical
               TabIndex        =   15
               Top             =   1650
               Width           =   375
            End
            Begin VB.CommandButton cmdView 
               Caption         =   "..."
               Height          =   300
               Index           =   1
               Left            =   1800
               TabIndex        =   9
               Top             =   930
               Width           =   315
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   1
               Left            =   2160
               TabIndex        =   52
               TabStop         =   0   'False
               Top             =   930
               Width           =   2715
               _ExtentX        =   4789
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   0
               Left            =   1050
               TabIndex        =   12
               Top             =   1650
               Width           =   1035
               _ExtentX        =   1826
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
               Left            =   2850
               TabIndex        =   14
               Top             =   1650
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskOrgId 
               Height          =   300
               Index           =   1
               Left            =   1050
               TabIndex        =   8
               Top             =   930
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   3
               Left            =   2160
               TabIndex        =   60
               TabStop         =   0   'False
               Top             =   1290
               Width           =   2715
               _ExtentX        =   4789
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
            Begin MSMask.MaskEdBox mskOrgId 
               Height          =   300
               Index           =   3
               Left            =   1050
               TabIndex        =   10
               Top             =   1290
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label lblReqType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทการขอ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   -15
               TabIndex        =   86
               Top             =   2070
               Width           =   1005
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   855
               TabIndex        =   61
               Top             =   1320
               Width           =   180
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตั้งแต่วันที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   210
               TabIndex        =   56
               Top             =   1665
               Width           =   780
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2580
               TabIndex        =   55
               Top             =   1695
               Width           =   180
            End
            Begin VB.Label lblyear2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   0
               TabIndex        =   54
               Top             =   600
               Width           =   975
            End
            Begin VB.Label lblorgid 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสศูนย์ฯ จาก"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   0
               TabIndex        =   53
               Top             =   960
               Width           =   1035
            End
         End
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   380
         Left            =   6270
         TabIndex        =   79
         Top             =   6480
         Width           =   1530
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00FF0000&
         Height          =   585
         Left            =   180
         TabIndex        =   58
         Top             =   6300
         Width           =   5955
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1110
            TabIndex        =   34
            Top             =   180
            Width           =   4365
            _ExtentX        =   7699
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
            Enabled         =   0   'False
            Height          =   285
            Left            =   60
            TabIndex        =   33
            Top             =   210
            Width           =   1095
         End
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   5490
            TabIndex        =   35
            Top             =   180
            Width           =   375
         End
      End
      Begin VB.CommandButton cmdPreView 
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   380
         Left            =   8130
         TabIndex        =   36
         Top             =   6480
         Width           =   1560
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   380
         Left            =   9975
         TabIndex        =   37
         Top             =   6480
         Width           =   1530
      End
      Begin MSComctlLib.TreeView treeReport 
         Height          =   6195
         Left            =   180
         TabIndex        =   0
         Top             =   90
         Width           =   5910
         _ExtentX        =   10425
         _ExtentY        =   10927
         _Version        =   393217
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
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   5670
         Top             =   6390
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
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
         ForeColor       =   &H00BB5500&
         Height          =   480
         Left            =   6210
         TabIndex        =   47
         Top             =   90
         Width           =   5340
      End
      Begin VB.Label lblRepName 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   6350
         TabIndex        =   59
         Top             =   540
         Visible         =   0   'False
         Width           =   1635
      End
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   38
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   42
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   41
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   40
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   39
         Top             =   0
         Width           =   1000
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS614"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ********** BUG COMMENT  GetBudgetYear(GetServerUserDate) BY TAWEEWAT 21/01/2005
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS614"
Private Const FORM_TITLE = "รายงาน"
Private Const SCREEN_ID = "EMSS614"

Private Const CONST_ORG_601_FROM = 0
Private Const CONST_ORG_601_TO = 5
Private Const CONST_ORG_602_FROM = 0
Private Const CONST_ORG_602_TO = 5
Private Const CONST_ORG_603_FROM = 1
Private Const CONST_ORG_603_TO = 3
Private Const CONST_ORG_604_FROM = 2
Private Const CONST_ORG_604_TO = 4
Private Const CONST_ORG_605_FROM = 2
Private Const CONST_ORG_605_TO = 4
Private Const CONST_ORG_606_FROM = 6
Private Const CONST_ORG_606_TO = 7

' ประเภทการขอซื้อจัดจ้าง
Private Const mAll As String = "A"
Private Const mInORG As String = "Y"
Private Const mOutORg As String = "N"
Private Const mPart As String = "P"

'REQ_TYPE
Private Const REQ_TYPE_1 As String = "1"
Private Const REQ_TYPE_2 As String = "2"

Private mCurrent_Key_Report As String
Private mErrCode As Long
Private mlastdateOfMonth As String
Private mORG_CODE(8) As String
Private ClsRpt As ClsReport

Private Const PART_TYPE_CODE_ALL = ""
Private Const PART_TYPE_CODE_01 = "01: ล้อยาง"
Private Const PART_TYPE_CODE_02 = "02: ไส้กรองอากาศ"
Private Const PART_TYPE_CODE_03 = "03: ไส้กรองอื่นๆ"
Private Const PART_TYPE_CODE_04 = "04: น้ำมันหล่อลื่น จารบี น้ำมันเบรค"
Private Const PART_TYPE_CODE_05 = "05: ใบมีด มุมใบมีด ฟัน เล็บ ฯลฯ"
Private Const PART_TYPE_CODE_06 = "06: แบตเตอรี่ น้ำกรด น้ำกลั่น"
Private Const PART_TYPE_CODE_07 = "07: อะไหล่"
Private Const PART_TYPE_CODE_08 = "08: ของใช้สิ้นเปลือง และวัสดุทั่วไปของโรงงาน"

Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
Dim FlagSelectRpt As Boolean
Dim strdateFr As String
Dim strdateTo As String
Dim mSCREEN_NO As String

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = CHK_TRUE Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & mCurrent_Key_Report & ".csv" 'treeReport.SelectedItem.Key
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

Private Sub SelectFile()
On Error GoTo ErrHandle

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   txtToFile.Text = cmdDialog.filename

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Hide
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function Login() As Boolean
   Login = True
End Function

Private Sub cmdPreView_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
'#############  validate report  ################
   If Not Validate_Data_Preview Then
      GoTo BEFORE_EXIT
   End If
   If chkToFile.value And txtToFile.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " Part File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
'#############  Load Form Preview ################
   Load frmPreview
   
   If Not Process_Report Then
      GoTo BEFORE_EXIT
   End If
   
   
   Set ClsRpt.VSPrinter = frmPreview.mSVSP
'#############  save file ################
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
'#############  Preview report  ################
   If Not ClsRpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
'############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   

BEFORE_EXIT:
   
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not ClsRpt Is Nothing Then Set ClsRpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not ClsRpt Is Nothing Then Set ClsRpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   Call gErrhandler.LogError(MODULE_NAME, "cmdPreView_Click")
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

Private Sub cmdView_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmEMSS640
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrgId(Index).Text = Format_OrgAddress(sData)
      txtOrgDesc(Index).Text = frm.gORG_NAME
      mORG_CODE(Index) = sData

      
   End If
'   mLock.UnlockUI
'   If mskOrgId(0).Enabled Then mskOrgId(0).SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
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
   
   
  Debug.Print "cmdPreview_Click", treeReport.SelectedItem.Text
  If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   '#############  validate report  ################
   If Not Validate_Data_Preview Then
      GoTo BEFORE_EXIT
   End If
   If chkToFile.value And txtToFile.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " Part File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If
'#############  Load Form Preview ################
  If Not Process_Report Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmPreview
   Set ClsRpt.VSPrinter = frmPreview.mSVSP

'#############  save file ################
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   '#############  Preview report  ################
   If Not ClsRpt.Previews(mErrCode) Then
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True)
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
      .Item(2).Picture = LoadResPicture("CALENDAR", 0)
      .Item(3).Picture = LoadResPicture("CALENDAR", 0)
      .Item(4).Picture = LoadResPicture("CALENDAR", 0)
      .Item(5).Picture = LoadResPicture("CALENDAR", 0)
      .Item(6).Picture = LoadResPicture("CALENDAR", 0)
      .Item(7).Picture = LoadResPicture("CALENDAR", 0)
   End With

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Call InitForm_Style(Me, True, True)
   
   Call LoadReport
      
   FlagSelectRpt = False
   Frame2.Visible = False
   cmdPreView.Visible = False
   cmdPrint.Visible = False
   txtToFile.Locked = True
   
   lblRepName.BackColor = &HFFFFFF
   
   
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

Private Sub AddItem()
On Error GoTo ErrHandle
   
   cbotype.Clear
   Call cbotype.AddItem("ทั้งหมด", 0)
   Call cbotype.AddItem("เบิกภายในศูนย์เครื่องจักรกล", 1)
   Call cbotype.AddItem("เบิกข้ามศูนย์เครื่องจักรกล", 2)
   Call cbotype.AddItem("จ้างซ่อม", 3)
   cbotype.listindex = 0
   
   cboReqType.Clear
   cboReqType.AddItem "จัดซื้อ"
   cboReqType.AddItem "จัดจ้าง"
   cboReqType.AddItem "ทั้งหมด"
   cboReqType.listindex = 2

   With cboPartType
      .Clear
      .AddItem PART_TYPE_CODE_ALL
      .AddItem PART_TYPE_CODE_01
      .AddItem PART_TYPE_CODE_02
      .AddItem PART_TYPE_CODE_03
      .AddItem PART_TYPE_CODE_04
      .AddItem PART_TYPE_CODE_05
      .AddItem PART_TYPE_CODE_06
      .AddItem PART_TYPE_CODE_07
      .AddItem PART_TYPE_CODE_08
      .listindex = 0
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItem")
   Err.Raise gErrhandler.LastErrNo, "AddItem", gErrhandler.LastErrMsg
End Sub

Private Sub LoadReport()
On Error GoTo ErrHandle

   Dim i As Long
   
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "EMSS607", "รายงาน"
   
   With treeReport
   
         '1****
         .Nodes.Add "EMSS607", tvwChild, "EMSR601", (i + 1) & ". รายงานสรุปการจัดซื้อ / จัดจ้าง"
         i = i + 1
         
         '2****
         .Nodes.Add "EMSS607", tvwChild, "EMSR602", (i + 1) & ". รายงานสรุปวงเงินค่าอะไหล่ / พัสดุ ที่ดำเนินการแล้ว"
         i = i + 1
         '3****
         .Nodes.Add "EMSS607", tvwChild, "EMSR603", (i + 1) & ". รายงานทะเบียนใบสั่งซื้อ"
         i = i + 1
         '4****
         .Nodes.Add "EMSS607", tvwChild, "EMSR604", (i + 1) & ". รายงานใบสั่งซื้อ แยกตามประเภทวัสดุ"
         i = i + 1
         '5****
         .Nodes.Add "EMSS607", tvwChild, "EMSR605", (i + 1) & ". รายงานใบสั่งจ้าง แยกตามประเภทวัสดุ"
         i = i + 1
         
         .Nodes.Add "EMSS607", tvwChild, "EMSR606", (i + 1) & ". รายงานสรุปใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28)"
         i = i + 1
    
    Call SetTreePermission(mSCREEN_NO, treeReport, gCurrBudgetEquipType)
        
   End With
   treeReport.Nodes(1).Expanded = True
   chkToFile.value = 0
'   cmdPrint.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   Err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS614 = Nothing
   frmMainMenu.Show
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
   If mskDate(Index).Text = gConstMskDate Then
      strdateFr = ""
      strdateTo = ""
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

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If mskDate(Index).Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskDate(Index))
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrgDesc(Index).Text = ""
   mORG_CODE(Index) = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If mskOrgId(Index).Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskOrgId(Index))
   End If
  ' If Trim$(mskOrgId(Index).Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgId(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
Dim pOrgName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim flagOrgTo As Boolean
   
   If KeyAscii = 13 Then
      If Index >= 3 Then
         flagOrgTo = True
      Else: flagOrgTo = False
      End If
      If mskOrgId(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgId(Index), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(Index).SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgId(Index), txtOrgDesc(Index), "รหัสศูนย์เครื่องจักรกล", Index) Then mLock.UnlockUI: mskOrgId(Index).SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_KeyPress")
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

Private Sub TreenReportClick()
On Error GoTo ErrHandle
   Dim i As Integer
   
   cmdToFile.Enabled = False
   Frame2.Visible = False
   Frame6.Visible = False
   cmdPreView.Visible = True
   cmdPrint.Visible = True
   FlagSelectRpt = True
   Call ClearField
   
   mCurrent_Key_Report = treeReport.SelectedItem.Key
   Frame3.Visible = False
   cmdPreView.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   lblReport.Caption = treeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
   If mCurrent_Key_Report <> "EMSS607" Then
      lblRepName.Caption = "(" & mCurrent_Key_Report & ")"
   Else
      lblRepName.Caption = ""
   End If
   Select Case mCurrent_Key_Report 'treeReport.SelectedItem.Key
      Case "EMSR601"
         Frame2.Visible = True
         Frame4.Visible = False
         Frame6.Visible = False
         Frame7.Visible = False
         Frame3.Visible = True
         Frame3.Top = 540
         
         txtyear(0).Text = ""
         mskOrgId(0).Mask = gConstOrg '"###-##"
         mskOrgId(0).Text = gConstOrgFormat
         
         txtyear(0).Text = gUser.Default_Budget_Year
         mskDate(6).Text = gConstMskDate
         mskDate(7).Text = gConstMskDate
         
         mskOrgId(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc(0).Text = gUser.Org_Name
         mskOrgId(CONST_ORG_601_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         mORG_CODE(CONST_ORG_601_FROM) = gUser.ORG_FULLCODE
         txtOrgDesc(CONST_ORG_601_FROM).Text = gUser.Org_Name
         
         Call AddItem
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
         txtToFile.Text = ""
         mLock.UnlockUI
         cbotype.SetFocus
      Case "EMSR602"
         Frame2.Visible = True
         Frame4.Visible = False
         Frame6.Visible = False
         Frame7.Visible = False
         chkToFile.Enabled = True
         Frame3.Visible = True
         Frame3.Top = 540
         
         txtyear(0).Text = ""
         mskDate(6).Text = gConstMskDate
         mskDate(7).Text = gConstMskDate
         
         mskOrgId(0).Mask = gConstOrg '"###-##"
         mskOrgId(0).Text = gConstOrgFormat
         
         txtyear(0).Text = gUser.Default_Budget_Year
         mskOrgId(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc(0).Text = gUser.Org_Name
         
         mskOrgId(CONST_ORG_602_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         mORG_CODE(CONST_ORG_602_FROM) = gUser.ORG_FULLCODE
         txtOrgDesc(CONST_ORG_602_FROM).Text = gUser.Org_Name
         
         Call AddItem
         
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
         txtToFile.Text = ""
         mLock.UnlockUI
         cbotype.SetFocus
         
      Case "EMSR603"
         Frame2.Visible = True
         Frame3.Visible = False
         Frame6.Visible = False
         Frame7.Visible = False
         chkToFile.Enabled = True
         Frame4.Visible = True
         Frame4.Top = 540
         txtyear(1).Text = ""
         mskOrgId(1).Mask = gConstOrg '"###-##"
         mskOrgId(1).Text = gConstOrgFormat
         mskDate(0).Text = gConstMskDate
         mskDate(1).Text = gConstMskDate
         
         txtyear(1).Text = gUser.Default_Budget_Year
         chkFull.value = False
         
         mskOrgId(1).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc(1).Text = gUser.Org_Name
         
         mskOrgId(CONST_ORG_603_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         mORG_CODE(CONST_ORG_603_FROM) = gUser.ORG_FULLCODE
         txtOrgDesc(CONST_ORG_603_FROM).Text = gUser.Org_Name
         
         Call AddItem
         
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
         txtToFile.Text = ""
         mLock.UnlockUI
         txtyear(1).SetFocus
         
      Case "EMSR604"
         Frame2.Visible = True
         Frame3.Visible = False
         Frame4.Visible = False
         Frame7.Visible = False
         chkToFile.Enabled = True
         Frame6.Visible = True
         Frame6.Top = 540
         'Frame6.Left = 6395
         
         lblPartType.Visible = True
         cboPartType.Visible = True
         cboPartType.Clear
         txtDoc_no.Text = ""
         mskOrgId(2).Mask = gConstOrg '"###-##"
         mskOrgId(2).Text = gConstOrgFormat
         mskDate(2).Text = gConstMskDate
         mskDate(3).Text = gConstMskDate

         Call AddItem

         mskOrgId(2).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc(2).Text = gUser.Org_Name
         
         mskOrgId(CONST_ORG_604_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         mORG_CODE(CONST_ORG_604_FROM) = gUser.ORG_FULLCODE
         txtOrgDesc(CONST_ORG_604_FROM).Text = gUser.Org_Name
         
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
         txtToFile.Text = ""
         mLock.UnlockUI
         txtDoc_no.SetFocus
         
      Case "EMSR605"
         Frame2.Visible = True
         Frame3.Visible = False
         Frame4.Visible = False
         Frame7.Visible = False
         chkToFile.Enabled = True
         Frame6.Visible = True
         Frame6.Top = 540
         'Frame6.Left = 6395
         
         lblPartType.Visible = False
         cboPartType.Visible = False
         cboPartType.Clear
         cboPartType.listindex = -1
         txtDoc_no.Text = ""

         mskOrgId(2).Mask = gConstOrg '"###-##"
         mskOrgId(2).Text = gConstOrgFormat
         mskDate(2).Text = gConstMskDate
         mskDate(3).Text = gConstMskDate
         
         mskOrgId(2).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc(2).Text = gUser.Org_Name
         
         mskOrgId(CONST_ORG_605_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         mORG_CODE(CONST_ORG_605_FROM) = gUser.ORG_FULLCODE
         txtOrgDesc(CONST_ORG_605_FROM).Text = gUser.Org_Name
         
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
         txtToFile.Text = ""
         mLock.UnlockUI
         txtDoc_no.SetFocus
         
      Case "EMSR606"
         Frame2.Visible = True
         Frame3.Visible = False
         Frame4.Visible = False
         Frame6.Visible = False
         chkToFile.Enabled = True
         Frame7.Visible = True
         Frame7.Top = 540
         'Frame6.Left = 6395
         txtDoc_no.Text = ""
         
         mskDate(2).Text = gConstMskDate
         mskDate(3).Text = gConstMskDate
         
         mskOrgId(6).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgDesc(6).Text = gUser.Org_Name
         
         mskOrgId(CONST_ORG_606_FROM).Text = Format_Org(gUser.ORG_FULLCODE)
         mORG_CODE(CONST_ORG_606_FROM) = gUser.ORG_FULLCODE
         txtOrgDesc(CONST_ORG_606_FROM).Text = gUser.Org_Name
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
         txtToFile.Text = ""
         mLock.UnlockUI
         mskOrgId(CONST_ORG_606_FROM).SetFocus
         
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreenReportClick")
   Err.Raise gErrhandler.LastErrNo, "TreenReportClick", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data_Preview() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strOrgdesc As String
Dim strXX As String
Dim flagchkmonth As Boolean
Dim sCompare As Long
Dim pStartDate As String
Dim pEndDate As String

   Validate_Data_Preview = False

   Select Case mCurrent_Key_Report 'treeReport.SelectedItem.Key

      Case "EMSR601" '================="EMSR601"===========================
      '/*  type
         If cbotype.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lbltype.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cbotype.Enabled Then cbotype.SetFocus
            GoTo BEFORE_EXIT
         End If

         If txtyear(0).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear1.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtyear(0).Enabled Then txtyear(0).SetFocus
            GoTo BEFORE_EXIT
         Else
               If Not Validate_Year(txtyear(0).Text) Then
                  If txtyear(0).Enabled Then txtyear(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
         End If
         
         If mskDate(6).Text <> gConstMskDate Or mskDate(7).Text <> gConstMskDate Then
            
            If Not Validate_Date(mskDate(6).Text, True, , "วันที่ จาก", , False) Then
               Me.Enabled = True
               If mskDate(6).Enabled Then
                  mskDate(6).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not Validate_Date(mskDate(7).Text, True, , "วันที่ ถึง", , False) Then
               Me.Enabled = True
               If mskDate(7).Enabled Then
                  mskDate(7).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not CheckDateFromTo(mskDate(6).Text, mskDate(7).Text, "วันที่ จาก", "วันที่ ถึง") Then
               Me.Enabled = True
               If mskDate(6).Enabled Then
                  mskDate(6).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not GetBudgetYear_DateRange(txtyear(0).Text, pStartDate, pEndDate) Then
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskDate(6).Text, pStartDate) > 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ จาก", "วันที่ จาก ต้องไม่น้อยกว่า วันที่เริ่มต้นปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate(6).Enabled Then
                  mskDate(6).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskDate(7).Text, pEndDate) < 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ ถึง", "วันที่ ถึง ต้องไม่มากกว่า วันที่สิ้นสุดปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate(7).Enabled Then
                  mskDate(7).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If

'         If txtOrgDesc(0).Text = "" Or mORG_CODE(0) = "" Then
'            If mskOrgId(0) <> gConstOrgFormat Then
'               If Not Validate_Org(mskOrgId(0), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(0).SetFocus: GoTo BEFORE_EXIT
'               If Not LoadDataOrg(mskOrgId(0), txtOrgDesc(0), "รหัสศูนย์เครื่องจักรกล", 0) Then mLock.UnlockUI: mskOrgId(0).SetFocus: GoTo BEFORE_EXIT
'            End If
'         End If

         If txtOrgDesc(CONST_ORG_601_FROM).Text = "" And mskOrgId(CONST_ORG_601_FROM).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_601_FROM), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_601_FROM).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_601_FROM), txtOrgDesc(CONST_ORG_601_FROM), "รหัสศูนย์เครื่องจักรกล", CONST_ORG_601_FROM) Then mLock.UnlockUI: mskOrgId(CONST_ORG_601_FROM).SetFocus: GoTo BEFORE_EXIT
         End If
         If txtOrgDesc(CONST_ORG_601_TO).Text = "" And mskOrgId(CONST_ORG_601_TO).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_601_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_601_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_601_TO), txtOrgDesc(CONST_ORG_601_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_601_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_601_TO).SetFocus: GoTo BEFORE_EXIT
         End If
         
         If Not mskOrgId(CONST_ORG_601_TO).Text <> gConstOrgFormat And mskOrgId(CONST_ORG_601_FROM).Text <> gConstOrgFormat Then
            mskOrgId(CONST_ORG_601_TO).Text = mskOrgId(CONST_ORG_601_FROM).Text
            If Not Validate_Org(mskOrgId(CONST_ORG_601_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_601_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_601_TO), txtOrgDesc(CONST_ORG_601_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_601_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_601_TO).SetFocus: GoTo BEFORE_EXIT
         End If
      
         If Not modUtil.CheckOrgFromTo(mORG_CODE(CONST_ORG_601_FROM), mORG_CODE(CONST_ORG_601_TO), " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
            mLock.UnlockUI
            mskOrgId(CONST_ORG_601_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If

      Case "EMSR602"  '================="EMSR602"===========================
      '/*  type
         If cbotype.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lbltype.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cbotype.Enabled Then cbotype.SetFocus
            GoTo BEFORE_EXIT
         End If

         If txtyear(0).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear1.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtyear(0).Enabled Then txtyear(0).SetFocus
            GoTo BEFORE_EXIT
         Else

               If Not Validate_Year(txtyear(0).Text) Then
                  If txtyear(0).Enabled Then txtyear(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
'            End If
         End If

         If mskDate(6).Text <> gConstMskDate Or mskDate(7).Text <> gConstMskDate Then
            
            
            If Not Validate_Date(mskDate(6).Text, True, , "วันที่ จาก", , False) Then
               Me.Enabled = True
               If mskDate(6).Enabled Then
                  mskDate(6).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not Validate_Date(mskDate(7).Text, True, , "วันที่ ถึง", , False) Then
               Me.Enabled = True
               If mskDate(7).Enabled Then
                  mskDate(7).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not CheckDateFromTo(mskDate(6).Text, mskDate(7).Text, "วันที่ จาก", "วันที่ ถึง") Then
               Me.Enabled = True
               If mskDate(6).Enabled Then
                  mskDate(6).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not GetBudgetYear_DateRange(txtyear(0).Text, pStartDate, pEndDate) Then
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskDate(6).Text, pStartDate) > 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ จาก", "วันที่ จาก ต้องไม่น้อยกว่า วันที่เริ่มต้นปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate(6).Enabled Then
                  mskDate(6).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskDate(7).Text, pEndDate) < 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ ถึง", "วันที่ ถึง ต้องไม่มากกว่า วันที่สิ้นสุดปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate(7).Enabled Then
                  mskDate(7).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If

'         If txtOrgDesc(0).Text = "" Or mORG_CODE(0) = "" Then
'            If mskOrgId(0) <> gConstOrgFormat Then
'               If Not Validate_Org(mskOrgId(0), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(0).SetFocus: GoTo BEFORE_EXIT
'               If Not LoadDataOrg(mskOrgId(0), txtOrgDesc(0), "รหัสศูนย์เครื่องจักรกล", 0) Then mLock.UnlockUI: mskOrgId(0).SetFocus: GoTo BEFORE_EXIT
'            End If
'         End If
   
         If txtOrgDesc(CONST_ORG_602_FROM).Text = "" And mskOrgId(CONST_ORG_602_FROM).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_602_FROM), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_602_FROM).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_602_FROM), txtOrgDesc(CONST_ORG_602_FROM), "รหัสศูนย์เครื่องจักรกล", CONST_ORG_602_FROM) Then mLock.UnlockUI: mskOrgId(CONST_ORG_602_FROM).SetFocus: GoTo BEFORE_EXIT
         End If
         If txtOrgDesc(CONST_ORG_602_TO).Text = "" And mskOrgId(CONST_ORG_602_TO).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_602_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_602_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_602_TO), txtOrgDesc(CONST_ORG_602_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_602_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_602_TO).SetFocus: GoTo BEFORE_EXIT
         End If
         
         If Not mskOrgId(CONST_ORG_602_TO).Text <> gConstOrgFormat And mskOrgId(CONST_ORG_602_FROM).Text <> gConstOrgFormat Then
            mskOrgId(CONST_ORG_602_TO).Text = mskOrgId(CONST_ORG_602_FROM).Text
            If Not Validate_Org(mskOrgId(CONST_ORG_602_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_602_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_602_TO), txtOrgDesc(CONST_ORG_602_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_602_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_602_TO).SetFocus: GoTo BEFORE_EXIT
         End If

         
         If Not modUtil.CheckOrgFromTo(mORG_CODE(CONST_ORG_602_FROM), mORG_CODE(CONST_ORG_602_TO), " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
            mLock.UnlockUI
            mskOrgId(CONST_ORG_602_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If

      Case "EMSR603"  '================="EMSR603"===========================
         If (Trim$(txtyear(1).Text) = "" And Trim$(mskOrgId(1).Text) = gConstOrgFormat And Trim$(mskDate(0).Text) = gConstMskDate And Trim$(mskDate(1).Text) = gConstMskDate) Then
            Call GetResMsg(0, "กรุณาระบุข้อมูลสำหรับการออกรายงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtyear(1).Enabled = True
            txtyear(1).SetFocus
            GoTo BEFORE_EXIT
         End If
            
         If txtyear(1).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblyear2.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtyear(1).Enabled Then txtyear(1).SetFocus
            GoTo BEFORE_EXIT
         Else
               If Not Validate_Year(txtyear(1).Text) Then
                  If txtyear(1).Enabled Then txtyear(1).SetFocus
                  GoTo BEFORE_EXIT
               End If
         End If
         
         If mskDate(0).Text <> gConstMskDate Or mskDate(1).Text <> gConstMskDate Then
            
            If Not Validate_Date(mskDate(0).Text, True, , "ตั้งแต่วันที่", , False) Then
               Me.Enabled = True
               If mskDate(0).Enabled Then
                  mskDate(0).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not Validate_Date(mskDate(1).Text, True, , "วันที่ ถึง", , False) Then
               Me.Enabled = True
               If mskDate(1).Enabled Then
                  mskDate(1).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "ตั้งแต่วันที่", "วันที่ ถึง") Then
               Me.Enabled = True
               If mskDate(0).Enabled Then
                  mskDate(0).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Not GetBudgetYear_DateRange(txtyear(1).Text, pStartDate, pEndDate) Then
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskDate(0).Text, pStartDate) > 0 Then
               MsgBox GetMsg(Invalid_Data, "ตั้งแต่วันที่", "ตั้งแต่วันที่ ต้องไม่น้อยกว่า วันที่เริ่มต้นปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate(0).Enabled Then
                  mskDate(0).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If DateCompare(mskDate(1).Text, pEndDate) < 0 Then
               MsgBox GetMsg(Invalid_Data, "วันที่ ถึง", "วันที่ ถึง ต้องไม่มากกว่า วันที่สิ้นสุดปีงบประมาณ"), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If mskDate(1).Enabled Then
                  mskDate(1).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If

            'If mskDate(0).Text <> gConstMskDate Then
            
            '   If Not Validate_Date_MaskEd(mskDate(0), "ตั้งแต่วันที่", True) Then
            '      mLock.UnlockUI
            '      mskDate(0).SetFocus
            '      GoTo BEFORE_EXIT
            '   End If
            
            '   If Trim$(mskDate(1).Text <> gConstMskDate) Then

            '      If Not Validate_Date_MaskEd(mskDate(1), "วันที่ถึง", True) Then
            '         mLock.UnlockUI
            '         mskDate(1).SetFocus
            '         GoTo BEFORE_EXIT
            '      End If

            '      sCompare = DateCompare(Trim$(mskDate(0).Text), Trim$(mskDate(1).Text))

            '      If sCompare < 0 Then
            '         Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลตั้งแต่วันที่น้อยกว่าวันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            '         mLock.UnlockUI
            '         mskDate(0).SetFocus
            '         GoTo BEFORE_EXIT
            '      End If
            '    End If
                
            'ElseIf mskDate(1).Text <> gConstMskDate Then
            '    Call GetResMsg(0, GetMsg(Missing_Data, "ตั้งแต่วันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            '    mLock.UnlockUI
            '    mskDate(0).SetFocus
            '    GoTo BEFORE_EXIT
            'End If
            
            If txtOrgDesc(CONST_ORG_603_FROM).Text = "" And mskOrgId(CONST_ORG_603_FROM).Text <> gConstOrgFormat Then
               If Not Validate_Org(mskOrgId(CONST_ORG_603_FROM), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_603_FROM).SetFocus: GoTo BEFORE_EXIT
               If Not LoadDataOrg(mskOrgId(CONST_ORG_603_FROM), txtOrgDesc(CONST_ORG_603_FROM), "รหัสศูนย์เครื่องจักรกล", CONST_ORG_603_FROM) Then mLock.UnlockUI: mskOrgId(CONST_ORG_603_FROM).SetFocus: GoTo BEFORE_EXIT
            End If
            If txtOrgDesc(CONST_ORG_603_TO).Text = "" And mskOrgId(CONST_ORG_603_TO).Text <> gConstOrgFormat Then
               If Not Validate_Org(mskOrgId(CONST_ORG_603_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_603_TO).SetFocus: GoTo BEFORE_EXIT
               If Not LoadDataOrg(mskOrgId(CONST_ORG_603_TO), txtOrgDesc(CONST_ORG_603_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_603_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_603_TO).SetFocus: GoTo BEFORE_EXIT
            End If
            
            If Not mskOrgId(CONST_ORG_603_TO).Text <> gConstOrgFormat And mskOrgId(CONST_ORG_603_FROM).Text <> gConstOrgFormat Then
               mskOrgId(CONST_ORG_603_TO).Text = mskOrgId(CONST_ORG_603_FROM).Text
               If Not Validate_Org(mskOrgId(CONST_ORG_603_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_603_TO).SetFocus: GoTo BEFORE_EXIT
               If Not LoadDataOrg(mskOrgId(CONST_ORG_603_TO), txtOrgDesc(CONST_ORG_603_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_603_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_603_TO).SetFocus: GoTo BEFORE_EXIT
            End If

            If Not modUtil.CheckOrgFromTo(mORG_CODE(CONST_ORG_603_FROM), mORG_CODE(CONST_ORG_603_TO), " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
              mLock.UnlockUI
              mskOrgId(CONST_ORG_603_FROM).SetFocus
              GoTo BEFORE_EXIT
           End If
      Case "EMSR604"  '========== EMSR604
      
            If (Trim$(txtDoc_no.Text) = "" And Trim$(mskOrgId(2).Text) = gConstOrgFormat And Trim$(mskDate(2).Text) = gConstMskDate And Trim$(mskDate(3).Text) = gConstMskDate) Then
               Call GetResMsg(0, "กรุณาระบุข้อมูลสำหรับการออกรายงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtDoc_no.Enabled = True
               txtDoc_no.SetFocus
               GoTo BEFORE_EXIT
            End If

            If mskDate(2).Text <> gConstMskDate Then
            
               If Not Validate_Date_MaskEd(mskDate(2), "ตั้งแต่วันที่", True) Then
                  mLock.UnlockUI
                  mskDate(2).SetFocus
                  GoTo BEFORE_EXIT
               End If
            
               If Trim$(mskDate(3).Text <> gConstMskDate) Then

                  If Not Validate_Date_MaskEd(mskDate(3), "วันที่ถึง", True) Then
                     mLock.UnlockUI
                     mskDate(3).SetFocus
                     GoTo BEFORE_EXIT
                  End If

                  sCompare = DateCompare(Trim$(mskDate(2).Text), Trim$(mskDate(3).Text))

                  If sCompare < 0 Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลตั้งแต่วันที่น้อยกว่าวันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     mskDate(2).SetFocus
                     GoTo BEFORE_EXIT
                  End If
                End If
                
            ElseIf mskDate(3).Text <> gConstMskDate Then
                Call GetResMsg(0, GetMsg(Missing_Data, "ตั้งแต่วันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                mLock.UnlockUI
                mskDate(2).SetFocus
                GoTo BEFORE_EXIT
                  
            End If
            
         If txtOrgDesc(CONST_ORG_604_FROM).Text = "" And mskOrgId(CONST_ORG_604_FROM).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_604_FROM), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_604_FROM).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_604_FROM), txtOrgDesc(CONST_ORG_604_FROM), "รหัสศูนย์เครื่องจักรกล", CONST_ORG_604_FROM) Then mLock.UnlockUI: mskOrgId(CONST_ORG_604_FROM).SetFocus: GoTo BEFORE_EXIT
         End If
         If txtOrgDesc(CONST_ORG_604_TO).Text = "" And mskOrgId(CONST_ORG_604_TO).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_604_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_604_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_604_TO), txtOrgDesc(CONST_ORG_604_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_604_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_605_TO).SetFocus: GoTo BEFORE_EXIT
         End If
         
         If Not mskOrgId(CONST_ORG_604_TO).Text <> gConstOrgFormat And mskOrgId(CONST_ORG_604_FROM).Text <> gConstOrgFormat Then
            mskOrgId(CONST_ORG_604_TO).Text = mskOrgId(CONST_ORG_604_FROM).Text
            If Not Validate_Org(mskOrgId(CONST_ORG_604_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_604_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_604_TO), txtOrgDesc(CONST_ORG_604_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_604_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_604_TO).SetFocus: GoTo BEFORE_EXIT
         End If
            
          If Not modUtil.CheckOrgFromTo(mORG_CODE(CONST_ORG_604_FROM), mORG_CODE(CONST_ORG_604_TO), " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
              mLock.UnlockUI
              mskOrgId(CONST_ORG_604_FROM).SetFocus
              GoTo BEFORE_EXIT
           End If
            
'         If cboPartType.Text = "" Then
'            Call GetResMsg(0, GetMsg(Missing_Data, lblPartType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            If cboPartType.Enabled Then cboPartType.SetFocus
'            GoTo BEFORE_EXIT
'         End If
            
        Case "EMSR605"     '========== EMSR605
      
            If (Trim$(txtDoc_no.Text) = "" And Trim$(mskOrgId(2).Text) = gConstOrgFormat And Trim$(mskDate(2).Text) = gConstMskDate And Trim$(mskDate(3).Text) = gConstMskDate) Then
               Call GetResMsg(0, "กรุณาระบุข้อมูลสำหรับการออกรายงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               txtDoc_no.Enabled = True
               txtDoc_no.SetFocus
               GoTo BEFORE_EXIT
            End If

            If mskDate(2).Text <> gConstMskDate Then
            
               If Not Validate_Date_MaskEd(mskDate(2), "ตั้งแต่วันที่", True) Then
                  mLock.UnlockUI
                  mskDate(2).SetFocus
                  GoTo BEFORE_EXIT
               End If
            
               If Trim$(mskDate(3).Text <> gConstMskDate) Then

                  If Not Validate_Date_MaskEd(mskDate(3), "วันที่ถึง", True) Then
                     mLock.UnlockUI
                     mskDate(3).SetFocus
                     GoTo BEFORE_EXIT
                  End If

                  sCompare = DateCompare(Trim$(mskDate(2).Text), Trim$(mskDate(3).Text))

                  If sCompare < 0 Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลตั้งแต่วันที่น้อยกว่าวันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     mskDate(2).SetFocus
                     GoTo BEFORE_EXIT
                  End If
                End If
                
            ElseIf mskDate(3).Text <> gConstMskDate Then
                Call GetResMsg(0, GetMsg(Missing_Data, "ตั้งแต่วันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                mLock.UnlockUI
                mskDate(2).SetFocus
                GoTo BEFORE_EXIT
                  
            End If
            
         If txtOrgDesc(CONST_ORG_605_FROM).Text = "" And mskOrgId(CONST_ORG_605_FROM).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_605_FROM), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_605_FROM).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_605_FROM), txtOrgDesc(CONST_ORG_605_FROM), "รหัสศูนย์เครื่องจักรกล", CONST_ORG_605_FROM) Then mLock.UnlockUI: mskOrgId(CONST_ORG_605_FROM).SetFocus: GoTo BEFORE_EXIT
         End If
         If txtOrgDesc(CONST_ORG_605_TO).Text = "" And mskOrgId(CONST_ORG_605_TO).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_605_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_605_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_605_TO), txtOrgDesc(CONST_ORG_605_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_605_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_605_TO).SetFocus: GoTo BEFORE_EXIT
         End If
         
         If Not mskOrgId(CONST_ORG_605_TO).Text <> gConstOrgFormat And mskOrgId(CONST_ORG_605_FROM).Text <> gConstOrgFormat Then
            mskOrgId(CONST_ORG_605_TO).Text = mskOrgId(CONST_ORG_605_FROM).Text
            If Not Validate_Org(mskOrgId(CONST_ORG_605_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_605_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_605_TO), txtOrgDesc(CONST_ORG_605_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_605_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_605_TO).SetFocus: GoTo BEFORE_EXIT
         End If
            
          If Not modUtil.CheckOrgFromTo(mORG_CODE(CONST_ORG_605_FROM), mORG_CODE(CONST_ORG_605_TO), " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
              mLock.UnlockUI
              mskOrgId(CONST_ORG_605_FROM).SetFocus
              GoTo BEFORE_EXIT
           End If
         
      Case "EMSR606"  '========== EMSR606
      
            
            If mskDate(4).Text <> gConstMskDate Then
            
               If Not Validate_Date_MaskEd(mskDate(4), "ตั้งแต่วันที่", True) Then
                  mLock.UnlockUI
                  mskDate(2).SetFocus
                  GoTo BEFORE_EXIT
               End If
            
               If Trim$(mskDate(5).Text <> gConstMskDate) Then

                  If Not Validate_Date_MaskEd(mskDate(5), "วันที่ถึง", True) Then
                     mLock.UnlockUI
                     mskDate(5).SetFocus
                     GoTo BEFORE_EXIT
                  End If

                  sCompare = DateCompare(Trim$(mskDate(4).Text), Trim$(mskDate(5).Text))

                  If sCompare < 0 Then
                     Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลตั้งแต่วันที่น้อยกว่าวันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     mskDate(4).SetFocus
                     GoTo BEFORE_EXIT
                  End If
                End If
                
            ElseIf mskDate(5).Text <> gConstMskDate Then
                Call GetResMsg(0, GetMsg(Missing_Data, "ตั้งแต่วันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                mLock.UnlockUI
                mskDate(4).SetFocus
                GoTo BEFORE_EXIT
                  
            End If
            
           
           
         If txtOrgDesc(CONST_ORG_606_FROM).Text = "" And mskOrgId(CONST_ORG_606_FROM).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_606_FROM), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_606_FROM).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_606_FROM), txtOrgDesc(CONST_ORG_606_FROM), "รหัสศูนย์เครื่องจักรกล", CONST_ORG_606_FROM) Then mLock.UnlockUI: mskOrgId(CONST_ORG_606_FROM).SetFocus: GoTo BEFORE_EXIT
         End If
         If txtOrgDesc(CONST_ORG_606_TO).Text = "" And mskOrgId(CONST_ORG_606_TO).Text <> gConstOrgFormat Then
            If Not Validate_Org(mskOrgId(CONST_ORG_606_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_606_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_606_TO), txtOrgDesc(CONST_ORG_606_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_606_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_606_TO).SetFocus: GoTo BEFORE_EXIT
         End If
         
         If Not mskOrgId(CONST_ORG_606_TO).Text <> gConstOrgFormat And mskOrgId(CONST_ORG_606_FROM).Text <> gConstOrgFormat Then
            mskOrgId(CONST_ORG_606_TO).Text = mskOrgId(CONST_ORG_606_FROM).Text
            If Not Validate_Org(mskOrgId(CONST_ORG_606_TO), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgId(CONST_ORG_606_TO).SetFocus: GoTo BEFORE_EXIT
            If Not LoadDataOrg(mskOrgId(CONST_ORG_606_TO), txtOrgDesc(CONST_ORG_606_TO), "รหัสศูนย์เครื่องจักรกล (ถึง)", CONST_ORG_606_TO) Then mLock.UnlockUI: mskOrgId(CONST_ORG_606_TO).SetFocus: GoTo BEFORE_EXIT
         End If
         
         If Not modUtil.CheckOrgFromTo(mORG_CODE(CONST_ORG_606_FROM), mORG_CODE(CONST_ORG_606_TO), " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
              mLock.UnlockUI
              mskOrgId(CONST_ORG_606_FROM).SetFocus
              GoTo BEFORE_EXIT
         End If
         
         If (Trim$(txtOrgDesc(CONST_ORG_606_FROM).Text) = "" And Trim$(mskDate(4).Text) = gConstMskDate And Trim$(mskDate(5).Text) = gConstMskDate) Then
               Call GetResMsg(0, "กรุณาระบุข้อมูลสำหรับการออกรายงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               mskOrgId(CONST_ORG_606_FROM).Enabled = True
               mskOrgId(CONST_ORG_606_FROM).SetFocus
               GoTo BEFORE_EXIT
            End If

            
   End Select
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   
   Validate_Data_Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data_Preview")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data_Preview", gErrhandler.LastErrMsg
End Function


Private Function Process_Report() As Boolean
On Error GoTo ErrHandle
Dim mstrTYPE As String
Dim cls As Object

   Process_Report = False
   
'   Load frmPreview
   
   Select Case mCurrent_Key_Report 'treeReport.SelectedItem.Key
   
      Case "EMSR601"
         Set ClsRpt = New clsRptEMSR601
         Call ClsRpt.AddParam(gUser.Org_ID, "ORG_ID")
         Call ClsRpt.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
         Call ClsRpt.AddParam(txtyear(0).Text, "BUDGET_YEAR")

         Call ClsRpt.AddParam(DateDMY2YMD(mskDate(6).Text), "REPORT_DATE_FR")
         Call ClsRpt.AddParam(DateDMY2YMD(mskDate(7).Text), "REPORT_DATE_TO")
         
         If cbotype.listindex = 0 Then
            mstrTYPE = mAll     'A = ทั้งหมด
         ElseIf cbotype.listindex = 1 Then
            mstrTYPE = mInORG   'Y = เบิกภายในศูนย์เครื่องจักรกล
         ElseIf cbotype.listindex = 2 Then
            mstrTYPE = mOutORg    'N = เบิกข้ามศูนย์เครื่องจักรกล
         ElseIf cbotype.listindex = 3 Then
            mstrTYPE = mPart     'P = จ้างซ่อม
         End If
         Call ClsRpt.AddParam(mstrTYPE, "SERVICE_OPTION")
         
         If mORG_CODE(CONST_ORG_601_FROM) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_601_FROM), "FROM_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_601_FROM).Text, "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_601_FROM).Text, "FROM_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "FROM_ORG_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_NAME")
         End If
         
         If mORG_CODE(CONST_ORG_601_TO) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_601_TO), "TO_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_601_TO).Text, "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_601_TO).Text, "TO_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "TO_ORG_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_NAME")
         End If
         
      Case "EMSR602"
         Set ClsRpt = New clsRptEMSR602
         
         Call ClsRpt.AddParam(gUser.Org_ID, "ORG_ID")
         Call ClsRpt.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
         Call ClsRpt.AddParam(txtyear(0).Text, "BUDGET_YEAR")
         
         Call ClsRpt.AddParam(DateDMY2YMD(mskDate(6).Text), "REPORT_DATE_FR")
         Call ClsRpt.AddParam(DateDMY2YMD(mskDate(7).Text), "REPORT_DATE_TO")
         
         If cbotype.listindex = 0 Then
            mstrTYPE = mAll   'A = ทั้งหมด
         ElseIf cbotype.listindex = 1 Then
            mstrTYPE = mInORG    'Y = เบิกภายในศูนย์เครื่องจักรกล
         ElseIf cbotype.listindex = 2 Then
            mstrTYPE = mOutORg   'N = เบิกข้ามศูนย์เครื่องจักรกล
         ElseIf cbotype.listindex = 3 Then
            mstrTYPE = mPart    'P = จ้างซ่อม
         End If
         Call ClsRpt.AddParam(mstrTYPE, "SERVICE_OPTION")

         If mORG_CODE(CONST_ORG_602_FROM) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_602_FROM), "FROM_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_602_FROM).Text, "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_602_FROM).Text, "FROM_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "FROM_ORG_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_NAME")
         End If
         
         If mORG_CODE(CONST_ORG_602_TO) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_602_TO), "TO_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_602_TO).Text, "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_602_TO).Text, "TO_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "TO_ORG_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_NAME")
         End If
         
   
      Case "EMSR603"
        
         Set ClsRpt = New clsRptEMSR603
                                  
         Call ClsRpt.AddParam(gUser.Org_ID, "ORG_ID")
         Call ClsRpt.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
         
         If mORG_CODE(CONST_ORG_603_FROM) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_603_FROM), "FROM_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_603_FROM).Text, "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_603_FROM).Text, "FROM_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "FROM_ORG_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_NAME")
         End If
         
         If mORG_CODE(CONST_ORG_603_TO) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_603_TO), "TO_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_603_TO).Text, "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_603_TO).Text, "TO_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "TO_ORG_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_NAME")
         End If
         
         strdateFr = mskDate(0).Text
         strdateTo = mskDate(1).Text
         
         If strdateFr <> gConstMskDate Then       ' date from
            Call ClsRpt.AddParam(DateDMY2YMD(strdateFr), "FROM_DATE")
         Else
            Call ClsRpt.AddParam("", "FROM_DATE")
         End If
         If strdateTo <> gConstMskDate Then       ' date to
            Call ClsRpt.AddParam(DateDMY2YMD(strdateTo), "TO_DATE")
         Else
            Call ClsRpt.AddParam("", "TO_DATE")
         End If
            
         If txtyear(1).Text <> "" Then ' year
            Call ClsRpt.AddParam(txtyear(1).Text, "BUDGET_YEAR")
         Else
            Call ClsRpt.AddParam("", "BUDGET_YEAR")
         End If
         
         Select Case cboReqType.listindex
            Case 0
               Call ClsRpt.AddParam(REQ_TYPE_1, "REQ_TYPE")
            Case 1
               Call ClsRpt.AddParam(REQ_TYPE_2, "REQ_TYPE")
            Case 2
               Call ClsRpt.AddParam("", "REQ_TYPE")
         End Select
         
         Call ClsRpt.AddParam(chkFull.value, "CHK_FULL")

      Case "EMSR604"
         Set ClsRpt = New clsRptEMSR604
         Call ClsRpt.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
         Call ClsRpt.AddParam(gUser.Org_ID, "ORG_ID")
         If txtDoc_no.Text <> "" Then
            Call ClsRpt.AddParam(txtDoc_no.Text, "DOC_NO")
         Else
            Call ClsRpt.AddParam("", "DOC_NO")
         End If
         
         If mORG_CODE(CONST_ORG_604_FROM) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_604_FROM), "FROM_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_604_FROM).Text, "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_604_FROM).Text, "FROM_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "FROM_ORG_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_NAME")
         End If
         
         If mORG_CODE(CONST_ORG_604_TO) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_604_TO), "TO_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_604_TO).Text, "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_604_TO).Text, "TO_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "TO_ORG_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_NAME")
         End If
         
         strdateFr = mskDate(2).Text
         strdateTo = mskDate(3).Text
         
         If strdateFr <> gConstMskDate Then       ' date from
            Call ClsRpt.AddParam(DateDMY2YMD(strdateFr), "FROM_DATE")
         Else
            Call ClsRpt.AddParam("", "FROM_DATE")
         End If
         If strdateTo <> gConstMskDate Then       ' date to
            Call ClsRpt.AddParam(DateDMY2YMD(strdateTo), "TO_DATE")
         Else
            Call ClsRpt.AddParam("", "TO_DATE")
         End If

         Dim strPartTypeCode As String
         Select Case cboPartType.listindex
            Case 1
               strPartTypeCode = "01"
            Case 2
               strPartTypeCode = "02"
            Case 3
               strPartTypeCode = "03"
            Case 4
               strPartTypeCode = "04"
            Case 5
               strPartTypeCode = "05"
            Case 6
               strPartTypeCode = "06"
            Case 7
               strPartTypeCode = "07"
            Case 8
               strPartTypeCode = "08"
         End Select

         Call ClsRpt.AddParam(strPartTypeCode, "PART_TYPE_CODE")

      Case "EMSR605"
         Set ClsRpt = New clsRptEMSR605
         Call ClsRpt.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
         Call ClsRpt.AddParam(gUser.Org_ID, "ORG_ID")
         If txtDoc_no.Text <> "" Then
            Call ClsRpt.AddParam(txtDoc_no.Text, "DOC_NO")
         Else
            Call ClsRpt.AddParam(txtDoc_no.Text, "DOC_NO")
         End If
         
         If mORG_CODE(CONST_ORG_605_FROM) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_605_FROM), "FROM_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_605_FROM).Text, "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_605_FROM).Text, "FROM_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "FROM_ORG_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_NAME")
         End If
         
         If mORG_CODE(CONST_ORG_605_TO) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_605_TO), "TO_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_605_TO).Text, "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_605_TO).Text, "TO_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "TO_ORG_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_NAME")
         End If
         
         strdateFr = mskDate(2).Text
         strdateTo = mskDate(3).Text
         
         If strdateFr <> gConstMskDate Then       ' date from
            Call ClsRpt.AddParam(DateDMY2YMD(strdateFr), "FROM_DATE")
         Else
            Call ClsRpt.AddParam("", "FROM_DATE")
         End If
         If strdateTo <> gConstMskDate Then       ' date to
            Call ClsRpt.AddParam(DateDMY2YMD(strdateTo), "TO_DATE")
         Else
            Call ClsRpt.AddParam("", "TO_DATE")
         End If
         
       Case "EMSR606"
       
         Set ClsRpt = New clsRptEMSR606
         Call ClsRpt.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
         Call ClsRpt.AddParam(gUser.Org_ID, "ORG_ID")
         
         
         If mORG_CODE(CONST_ORG_606_FROM) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_606_FROM), "FROM_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_606_FROM).Text, "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_606_FROM).Text, "FROM_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "FROM_ORG_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "FROM_ORG_FULL_NAME")
         End If
         
         If mORG_CODE(CONST_ORG_606_TO) <> "" Then
            Call ClsRpt.AddParam(mORG_CODE(CONST_ORG_606_TO), "TO_ORG_CODE")
            Call ClsRpt.AddParam(mskOrgId(CONST_ORG_606_TO).Text, "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam(txtOrgDesc(CONST_ORG_606_TO).Text, "TO_ORG_FULL_NAME")
         Else
            Call ClsRpt.AddParam("", "TO_ORG_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_CODE")
            Call ClsRpt.AddParam("", "TO_ORG_FULL_NAME")
         End If
         
         strdateFr = mskDate(4).Text
         strdateTo = mskDate(5).Text
         
         If strdateFr <> gConstMskDate Then       ' date from
            Call ClsRpt.AddParam(DateDMY2YMD(strdateFr), "FROM_DATE")
         Else
            Call ClsRpt.AddParam("", "FROM_DATE")
         End If
         If strdateTo <> gConstMskDate Then       ' date to
            Call ClsRpt.AddParam(DateDMY2YMD(strdateTo), "TO_DATE")
         Else
            Call ClsRpt.AddParam("", "TO_DATE")
         End If
                 
         
   End Select
   Process_Report = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Process_Report")
   Err.Raise gErrhandler.LastErrNo, "Process_Report", gErrhandler.LastErrMsg
End Function

Private Function Validate_Year(pData As String) As Boolean
On Error GoTo ErrHandle
   
   Validate_Year = False
   
   If Not IsNumeric(pData) Or Len(pData) <> 4 Or val(pData) < val(gConstYearLimit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblyear1.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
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

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String, Index As Integer) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   LoadDataOrg = False

   sDataOrg = Format_OrgAddress(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT


   If Not CallService(gSASc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT
   
   mORG_CODE(Index) = gSASc.SASDGetValue(rcode, "ORG_CODE") & gSASc.SASDGetValue(rcode, "ORG_SUBCODE")
   txtName.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")
   
   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataORG")
   Err.Raise gErrhandler.LastErrNo, "LoadDataORG", gErrhandler.LastErrMsg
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
Private Function ClearField()
On Error GoTo ErrHandle
   Dim ctl As control
   
   For Each ctl In Me.Controls
      If TypeOf ctl Is SmartTextBox Then
         ctl.Text = ""
      End If
      If TypeOf ctl Is ComboBox Then
         ctl.listindex = -1
      End If
      If TypeOf ctl Is MaskEdBox Then
         ctl.Text = ClearMskEd(ctl)
      End If
      
   Next ctl
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Function
