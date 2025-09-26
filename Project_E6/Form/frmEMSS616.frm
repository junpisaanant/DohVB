VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS616 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7470
   ClientLeft      =   -345
   ClientTop       =   1575
   ClientWidth     =   11835
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7470
   ScaleWidth      =   11835
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2820
      Left            =   50
      TabIndex        =   6
      Top             =   50
      Width           =   11580
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   400
         Left            =   10180
         TabIndex        =   22
         Top             =   240
         Width           =   1200
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   400
         Left            =   10180
         TabIndex        =   21
         Top             =   690
         Width           =   1200
      End
      Begin VB.PictureBox Picture1 
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   20
         Top             =   0
         Width           =   0
      End
      Begin VB.PictureBox Picture2 
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   19
         Top             =   0
         Width           =   0
      End
      Begin VB.CommandButton cmdOrgID 
         Caption         =   "..."
         Height          =   315
         Left            =   2550
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   240
         Width           =   365
      End
      Begin VB.CommandButton cmdDohNo 
         Caption         =   "..."
         Height          =   315
         Left            =   3090
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   2055
         Width           =   365
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         ItemData        =   "frmEMSS616.frx":0000
         Left            =   1860
         List            =   "frmEMSS616.frx":0002
         TabIndex        =   16
         Top             =   2400
         Width           =   1605
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   6525
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   1320
         Width           =   365
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   9300
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   1320
         Width           =   365
      End
      Begin VB.ComboBox cboOption 
         Height          =   315
         Left            =   5430
         TabIndex        =   13
         Top             =   2055
         Width           =   2535
      End
      Begin VB.ComboBox cboPayStatus 
         Height          =   315
         ItemData        =   "frmEMSS616.frx":0004
         Left            =   5430
         List            =   "frmEMSS616.frx":0006
         TabIndex        =   12
         Top             =   2400
         Width           =   1575
      End
      Begin VB.CommandButton cmdEq_TypeTo 
         Caption         =   "..."
         Height          =   315
         Left            =   6840
         TabIndex        =   11
         Top             =   960
         Width           =   365
      End
      Begin VB.CommandButton cmdEq_Type 
         Caption         =   "..."
         Height          =   315
         Left            =   2550
         TabIndex        =   10
         Top             =   960
         Width           =   365
      End
      Begin VB.CommandButton cmdOrgIDTo 
         Caption         =   "..."
         Height          =   315
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   240
         Width           =   365
      End
      Begin VB.CommandButton cmdBuyOrgFrom 
         Caption         =   "..."
         Height          =   315
         Left            =   2550
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   600
         Width           =   365
      End
      Begin VB.CommandButton cmdBuyOrgTo 
         Caption         =   "..."
         Height          =   315
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   600
         Width           =   365
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2920
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   240
         Width           =   2865
         _ExtentX        =   5054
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
      Begin EMS.SmartTextBox txtF104_No 
         Height          =   315
         Left            =   1860
         TabIndex        =   24
         Top             =   1320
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
      Begin EMS.SmartTextBox txtF101_No 
         Height          =   315
         Left            =   1860
         TabIndex        =   25
         Top             =   1680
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
      Begin EMS.SmartTextBox txtF128_No 
         Height          =   315
         Left            =   5430
         TabIndex        =   26
         Top             =   1680
         Width           =   1815
         _ExtentX        =   3201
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
      Begin MSMask.MaskEdBox MskOrgCode 
         Height          =   315
         Left            =   1860
         TabIndex        =   27
         Top             =   240
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDohNo 
         Height          =   315
         Left            =   1860
         TabIndex        =   28
         Top             =   2055
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   5430
         TabIndex        =   29
         Top             =   1320
         Width           =   1065
         _ExtentX        =   1879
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
         Left            =   8210
         TabIndex        =   30
         Top             =   1320
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF20_no 
         Height          =   315
         Left            =   8210
         TabIndex        =   31
         Top             =   1680
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtEQ_TypeCode 
         Height          =   315
         Left            =   1860
         TabIndex        =   32
         Top             =   960
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtEQ_TypeCodeTo 
         Height          =   315
         Left            =   6150
         TabIndex        =   33
         Top             =   960
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtEQ_TypeName 
         Height          =   315
         Left            =   2920
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   960
         Width           =   2865
         _ExtentX        =   5054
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
      Begin EMS.SmartTextBox txtEQ_TypeNameTo 
         Height          =   315
         Left            =   7220
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   960
         Width           =   2865
         _ExtentX        =   5054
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
      Begin EMS.SmartTextBox txtOrgNameTo 
         Height          =   315
         Left            =   7220
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   240
         Width           =   2865
         _ExtentX        =   5054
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
      Begin MSMask.MaskEdBox MskOrgCodeTo 
         Height          =   315
         Left            =   6150
         TabIndex        =   37
         Top             =   240
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBuyOrgNameFrom 
         Height          =   315
         Left            =   2920
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   600
         Width           =   2865
         _ExtentX        =   5054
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
      Begin MSMask.MaskEdBox mskBuyOrgCodeFrom 
         Height          =   315
         Left            =   1860
         TabIndex        =   39
         Top             =   600
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBuyOrgNameTo 
         Height          =   315
         Left            =   7220
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   600
         Width           =   2865
         _ExtentX        =   5054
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
      Begin MSMask.MaskEdBox mskBuyOrgCodeTo 
         Height          =   315
         Left            =   6150
         TabIndex        =   41
         Top             =   600
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblEngId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   235
         TabIndex        =   57
         Top             =   2115
         Width           =   1560
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   955
         TabIndex        =   56
         Top             =   1380
         Width           =   840
      End
      Begin VB.Label lblReqOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   535
         TabIndex        =   55
         Top             =   300
         Width           =   1260
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.1-01"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   940
         TabIndex        =   54
         Top             =   1740
         Width           =   855
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.1-28"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4470
         TabIndex        =   53
         Top             =   1740
         Width           =   870
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะเอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   805
         TabIndex        =   52
         Top             =   2460
         Width           =   990
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตั้งแต่วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4620
         TabIndex        =   51
         Top             =   1380
         Width           =   720
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7970
         TabIndex        =   50
         Top             =   1380
         Width           =   180
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการขอซื้อ/จ้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3825
         TabIndex        =   49
         Top             =   2115
         Width           =   1515
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะการจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4350
         TabIndex        =   48
         Top             =   2460
         Width           =   1005
      End
      Begin VB.Label lblEqType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   40
         TabIndex        =   47
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5880
         TabIndex        =   46
         Top             =   1020
         Width           =   180
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.20"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7400
         TabIndex        =   45
         Top             =   1740
         Width           =   750
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5880
         TabIndex        =   44
         Top             =   300
         Width           =   180
      End
      Begin VB.Label lblBuyOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลผู้ซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   235
         TabIndex        =   43
         Top             =   660
         Width           =   1560
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5880
         TabIndex        =   42
         Top             =   660
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   400
      Left            =   50
      TabIndex        =   0
      Top             =   6570
      Width           =   1365
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   400
      Left            =   10260
      TabIndex        =   3
      Top             =   6600
      Width           =   1365
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7830
      Top             =   6570
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   5
      Top             =   6450
      Width           =   6285
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   2
         Top             =   180
         Width           =   4485
         _ExtentX        =   7911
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
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   5760
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   1
         Top             =   210
         Width           =   1095
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3570
      Left            =   45
      TabIndex        =   58
      Top             =   2880
      Width           =   11580
      _ExtentX        =   20426
      _ExtentY        =   6297
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS616.frx":0008
      FormatStyle(2)  =   "frmEMSS616.frx":0164
      FormatStyle(3)  =   "frmEMSS616.frx":0214
      FormatStyle(4)  =   "frmEMSS616.frx":02C8
      FormatStyle(5)  =   "frmEMSS616.frx":03A0
      FormatStyle(6)  =   "frmEMSS616.frx":0458
      ImageCount      =   0
      PrinterProperties=   "frmEMSS616.frx":0538
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS616"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private mGridEX As CGridEX
Private MArray As CgrdArray
Private mClsReport As ClsReport

Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const MODULE_NAME = "frmEMSS616"
Private Const TITLE_NAME = "สืบค้นการจัดซื้อพัสดุเพื่อซ่อมเอง"
Private Const SCREEN_ID = "EMSS616"

Private Const CONST_COL_COUNT = 26
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_BUY_ORG_ID = 3
Private Const CONST_BUY_ORG_CODE = 4
Private Const CONST_BUY_ORG_NAME = 5
Private Const CONST_F104_ID = 6
Private Const CONST_F104_NO = 7
Private Const CONST_F104_DATE = 8
Private Const CONST_DOH_ID = 9
Private Const CONST_DOH_NO = 10
Private Const CONST_F020_ID = 11
Private Const CONST_F020_NO = 12
Private Const CONST_F020_DATE = 13
Private Const CONST_F101_ID = 14
Private Const CONST_F101_NO = 15
Private Const CONST_F101_DATE = 16
Private Const CONST_F101_PRICE = 17
Private Const CONST_F122_NO = 18
Private Const CONST_F122_DATE = 19
Private Const CONST_F128_ID = 20
Private Const CONST_F128_NO = 21
Private Const CONST_F128_DATE = 22
Private Const CONST_F128_PRICE = 23
Private Const CONST_CONSIGNEE_DATE = 24
Private Const CONST_PAY_DATE = 25

Private Const REQ_STATUS_O = "รอดำเนินการ"
Private Const REQ_STATUS_V = "ขอเบิกข้ามศูนย์เครื่องจักรกล"
Private Const REQ_STATUS_R = "ขออนุมัติวงเงิน"
Private Const REQ_STATUS_Q = "เปรียบเทียบราคา"
Private Const REQ_STATUS_A = "อนุมัติจัดซื้อ/จ้าง"
Private Const REQ_STATUS_C = "ตรวจรับแล้ว"
Private Const TOTAL_STATUS = "ทั้งหมด"

Private Const PAY_STATUS_N = "จ่ายครบ"
Private Const PAY_STATUS_Y = "จ่ายไม่ครบ"

Private Const OPTION_Y = "เบิกภายในศูนย์เครื่องจักรกล"
Private Const OPTION_N = "เบิกข้ามศูนย์เครื่องจักรกล"
Private Const OPTION_A = "ทั้งหมด"

Private mConstMachineFormat As String
Private BUDGET_EQUIP_TYPE As String
Private DOH_ID As String
Private Org_Code As String
Private ORG_CODE_TO As String
Private EQ_CODE As String
Private EQ_CODE_TO As String




Private Sub cboOption_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOption_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cboPayStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboPayStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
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

   If chkToFile.value = checked Then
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

Private Sub cmdBuyOrgFrom_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   sData = frm.gORG_CODE & frm.gORG_SUBCODE
   mskBuyOrgCodeFrom.Text = Format_OrgAddress(sData)
   txtBuyOrgNameFrom.Text = frm.gORG_NAME
   
   mLock.UnlockUI
   If mskBuyOrgCodeFrom.Enabled Then
      mskBuyOrgCodeFrom.SetFocus
   End If
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdBuyOrgFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBuyOrgTo_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   sData = frm.gORG_CODE & frm.gORG_SUBCODE
   mskBuyOrgCodeTo.Text = Format_OrgAddress(sData)
   txtBuyOrgNameTo.Text = frm.gORG_NAME
   
   mLock.UnlockUI
   If mskBuyOrgCodeTo.Enabled Then
      mskBuyOrgCodeTo.SetFocus
   End If
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdBuyOrgTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearField
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS128
   Dim sData As String

   Set frm = New frmEMSS128
   Load frm
   
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      DOH_ID = frm.sDOH_ID
      mskDohNo.Text = frm.DOH_NO
   End If
   
   mLock.UnlockUI
   mskDohNo.SetFocus
   Unload frm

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

Private Sub cmdEq_Type_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   frm.Show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   txtEQ_TypeCode.Text = frm.gId
   txtEQ_TypeName.Text = frm.gDesc
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEq_TypeTo_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   frm.Show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   txtEQ_TypeCodeTo.Text = frm.gId
   txtEQ_TypeNameTo.Text = frm.gDesc
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_TypeTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set MArray = Nothing
   Set frmEMSS616 = Nothing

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

Private Sub cmdOrgID_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      Org_Code = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      MskOrgCode.Text = Format_OrgAddress(sData)
      txtOrgName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   MskOrgCode.SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgIDTo_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      ORG_CODE_TO = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      MskOrgCodeTo.Text = Format_OrgAddress(sData)
      txtOrgNameTo.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   MskOrgCode.SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgIDTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
If Not mLock.lockUI Then
   Exit Sub
End If

   Dim Errcode As Long

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS616

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = MArray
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
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   
   If Not ValidateData Then
      MArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT
   End If

   If Not LoadData Then
      MArray.Clear
      mGridEX.Rebind
      cmdPrint.Enabled = False
      chkToFile.value = False
      Frame3.Enabled = False
   Else
      cmdPrint.Enabled = True
      Frame3.Enabled = True
      mLock.UnlockUI
      grdData.SetFocus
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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
      txtToFile.Locked = True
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
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set MArray = New CgrdArray
   
   Call initGrid
   Call SetTabIndex
   Call LoadStatus
   Call LoadOption
   
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      'ในเงินทุน
      mskDohNo.Mask = gConstMachineMask9
      mConstMachineFormat = gConstMachineFormat9
   Else
      ' นอกเงินทุน
      mskDohNo.Mask = gConstMachineMask8
      mConstMachineFormat = gConstMachineFormat8
   End If
   
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
      
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   MskOrgCode.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
   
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

Private Sub LoadStatus()
On Error GoTo ErrHandle

   With cboStatus
      .Clear
      '.AddItem REQ_STATUS_O
      '.AddItem REQ_STATUS_V
      .AddItem REQ_STATUS_R
      '.AddItem REQ_STATUS_Q
      .AddItem REQ_STATUS_A
      .AddItem REQ_STATUS_C
      .AddItem TOTAL_STATUS
      .listindex = 3
   End With

   With cboPayStatus
        .AddItem PAY_STATUS_Y
        .AddItem PAY_STATUS_N
        .AddItem TOTAL_STATUS
   End With
   cboPayStatus.listindex = 2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadStatus")
   Err.Raise gErrhandler.LastErrNo, "LoadStatus", gErrhandler.LastErrMsg
End Sub

Private Sub LoadOption()
On Error GoTo ErrHandle

   With cboOption
      .Clear
      .AddItem OPTION_Y
      .AddItem OPTION_N
      .AddItem OPTION_A
      .listindex = 2
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadOption")
   Err.Raise gErrhandler.LastErrNo, "LoadOption", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim colNew As JSColumn

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงศูนย์เครื่องจักรกล", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงศูนย์เครื่องจักรกลผู้ซื้อ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกลผู้ซื้อ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้ซื้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่ใบเบิก", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำใบเบิก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหมายเลขเครื่องจักรกล", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่ใบเบิกข้ามศูนย์เครื่องจักรกล", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.20", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ พ.20", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเลขที่ใบขอซื้อขอจ้าง", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-01", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ พ.1-01", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา พ.1-01", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-22", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-22", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงใบสั่งซื้อสั่งจ้าง", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ พ.1-28", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา พ.1-28", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่าย", 3, jgexAlignCenter)
   
   m_TotalWidth = 44

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
 grdData.Columns(1).Width = 2430
 grdData.Columns(2).Width = 2025
 grdData.Columns(3).Width = 2415
 grdData.Columns(4).Width = 2430
 grdData.Columns(5).Width = 2025
 grdData.Columns(6).Width = 2415
 grdData.Columns(7).Width = 2010
 grdData.Columns(8).Width = 1950
 grdData.Columns(9).Width = 1425
 grdData.Columns(10).Width = 2730
 grdData.Columns(11).Width = 1770
 grdData.Columns(12).Width = 3540
 grdData.Columns(13).Width = 1890
 grdData.Columns(14).Width = 1305
 grdData.Columns(15).Width = 2520
 grdData.Columns(16).Width = 1980
 grdData.Columns(17).Width = 1515
 grdData.Columns(18).Width = 1500
 grdData.Columns(19).Width = 1935
 grdData.Columns(20).Width = 1305
 grdData.Columns(21).Width = 2130
 grdData.Columns(22).Width = 2085
 grdData.Columns(23).Width = 1485
 grdData.Columns(24).Width = 1530
 grdData.Columns(25).Width = 1185
 grdData.Columns(26).Width = 1260
 

   Call MArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, MArray, , True)

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   
   Dim sF101_NO As String
   Dim sF101_NO_LIKE As String
   Dim sF104_NO As String
   Dim sF104_NO_LIKE As String
   Dim sF128_NO As String
   Dim sF128_NO_LIKE As String
   Dim sF020_no As String
   Dim sF020_NO_LIKE As String
   Dim sBuyOrgCodeFrom As String
   Dim sBuyOrgCodeTo As String
   
   Dim pData() As String
   Dim i As Long, RowCnt As Long
   Dim lRows As Long, lCols As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
            
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   
   sF104_NO = ReplaceStarWithPercent(Trim$(txtF104_No.Text), sF104_NO_LIKE)
   sF101_NO = ReplaceStarWithPercent(Trim$(txtF101_No.Text), sF101_NO_LIKE)
   sF128_NO = ReplaceStarWithPercent(Trim$(txtF128_No.Text), sF128_NO_LIKE)
   sF020_no = ReplaceStarWithPercent(Trim$(txtF20_no.Text), sF020_NO_LIKE)
   
   
   Org_Code = Replace(MskOrgCode.Text, "-", "")
   ORG_CODE_TO = Replace(MskOrgCodeTo.Text, "-", "")
   
   sBuyOrgCodeFrom = IIf(mskBuyOrgCodeFrom.Text = gConstOrgFormat, "", Format_Org(mskBuyOrgCodeFrom.Text, False))
   sBuyOrgCodeTo = IIf(mskBuyOrgCodeTo.Text = gConstOrgFormat, "", Format_Org(mskBuyOrgCodeTo.Text, False))


   If Trim$(txtOrgName.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_CODE", Org_Code) Then GoTo BEFORE_EXIT
   End If

   If Trim$(txtOrgNameTo.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TO_ORG_CODE", ORG_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FROM_BUY_ORG_CODE", sBuyOrgCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_BUY_ORG_CODE", sBuyOrgCodeTo) Then GoTo BEFORE_EXIT

   If Len(Trim$(txtEQ_TypeCode.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_EQ_TYPE_CODE", EQ_CODE) Then GoTo BEFORE_EXIT
   End If
  
   If Len(Trim$(txtEQ_TypeCodeTo.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "TO_EQ_TYPE_CODE", EQ_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtF20_no.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F020_NO", sF020_no) Then GoTo BEFORE_EXIT
   End If
   
   
   If Not SASDAddVar(gSASc, pSASD, "F020_NO_LIKE", sF020_NO_LIKE) Then GoTo BEFORE_EXIT

   
   If Trim$(mskDohNo.Text) <> mConstMachineFormat Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", Format_Machine(Trim$(mskDohNo.Text), False)) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtF104_No.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "F104_NO", sF104_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtF101_No.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "F101_NO", sF101_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtF128_No.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "F128_NO", sF128_NO) Then GoTo BEFORE_EXIT
   End If
         
   If Len(BUDGET_EQUIP_TYPE) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "F128_NO_LIKE", sF128_NO_LIKE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_NO_LIKE", sF101_NO_LIKE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F104_NO_LIKE", sF104_NO_LIKE) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TO_DATE", DateDMY2YMD(Trim$(mskDate(1).Text))) Then GoTo BEFORE_EXIT
   ElseIf mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
   End If
      
   Select Case cboOption.Text
     Case OPTION_A: If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "A") Then GoTo BEFORE_EXIT
     Case OPTION_N: If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "N") Then GoTo BEFORE_EXIT
     Case OPTION_Y: If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "Y") Then GoTo BEFORE_EXIT
     Case Else: GoTo BEFORE_EXIT
   End Select
   
   Select Case cboPayStatus.Text
      Case PAY_STATUS_Y: If Not SASDAddVar(gSASc, pSASD, "FLAG_PARTIAL_REC", "Y") Then GoTo BEFORE_EXIT
      Case PAY_STATUS_N: If Not SASDAddVar(gSASc, pSASD, "FLAG_PARTIAL_REC", "N") Then GoTo BEFORE_EXIT
   End Select

   Select Case cboStatus.Text
      Case REQ_STATUS_O: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "O") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_V: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "V") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_R: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "R") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_Q: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "Q") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_A: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "A") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_C: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "C") Then GoTo BEFORE_EXIT
      Case TOTAL_STATUS: '
      Case Else: GoTo BEFORE_EXIT
   End Select


   If Not CallService(gSASc, "E6_SrhInhouse", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then
      blnFlagOverLimitRows = True
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      MsgBox "ไม่สามารถแสดงข้อมูลได้ เนื่องจาก" & vbNewLine & "สืบค้นได้เฉพาะศูนย์เครื่องจักรกลภายใต้สายบังคับบัญชา" & vbNewLine & "และศูนย์เครื่องจักรกลตนเองเท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   MArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCnt = val(sData)
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For lRows = 0 To RowCnt - 1
      lCols = 1
      sData = SASDGetValue_Array(gSASc, rcode, "RECORD", lRows)
      
      pData(CONST_ORG_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_ORG_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lCols, bEOF)
      
      pData(CONST_BUY_ORG_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_BUY_ORG_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_BUY_ORG_NAME) = GetParam(sData, lCols, bEOF)
      
      pData(CONST_F104_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_F104_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F104_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONST_DOH_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_DOH_NO) = Format_Machine(GetParam(sData, lCols, bEOF))
      
      pData(CONST_F020_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_F020_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F020_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONST_F101_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_F101_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F101_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONST_F128_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_F128_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F128_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONST_CONSIGNEE_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      pData(CONST_PAY_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      If pData(CONST_F128_ID) <> "" Then
         pData(CONST_F128_PRICE) = Format_Number(GetParam(sData, lCols, bEOF))
      Else
         pData(CONST_F128_PRICE) = Format_Number(GetParam(sData, lCols, bEOF), , , True)
      End If
      If pData(CONST_F101_ID) <> "" Then
         pData(CONST_F101_PRICE) = Format_Number(GetParam(sData, lCols, bEOF))
      Else
         pData(CONST_F101_PRICE) = Format_Number(GetParam(sData, lCols, bEOF), , , True)
      End If
      pData(CONST_F122_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F122_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))



      MArray.Add pData
      If bEOF Then Exit For
   Next lRows
      
   mGridEX.Rebind
   
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub mskBuyOrgCodeFrom_Change()
On Error GoTo ErrHandle
   
   txtBuyOrgNameFrom.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskBuyOrgCodeFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeFrom_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mskBuyOrgCodeFrom.Text = gConstOrgFormat Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskBuyOrgCodeFrom, , "รหัสศูนย์เครื่องจักรกลผู้ซื้อ") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataOrg(mskBuyOrgCodeFrom, txtBuyOrgNameFrom, "รหัสศูนย์เครื่องจักรกลผู้ซื้อ") Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeFrom_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeTo_Change()
On Error GoTo ErrHandle
   
   txtBuyOrgNameTo.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskBuyOrgCodeTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeTo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mskBuyOrgCodeTo.Text = gConstOrgFormat Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskBuyOrgCodeTo, , "ถึง") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataOrg(mskBuyOrgCodeTo, txtBuyOrgNameTo, "ถึง") Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeTo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call ClearGrid
   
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

Private Sub mskDohNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtOrgName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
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

   MskOrgCode.Text = gConstOrgFormat
   mskDohNo.Text = mConstMachineFormat
   MArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI
   MskOrgCode.SetFocus
   cboOption.listindex = 2
   cboStatus.listindex = 3
   cboPayStatus.listindex = 2
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
Dim sOrgCode As String, sOrgSubCode As String
On Error GoTo ErrHandle

   Dim sCompare As Long

   ValidateData = False
   
   If txtOrgName.Text = "" Then
      If MskOrgCode.Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(MskOrgCode.Text, sOrgCode, sOrgSubCode)
         MskOrgCode.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(MskOrgCode, True, lblReqOrg.Caption & " จาก") Then
            mLock.UnlockUI
            If MskOrgCode.Enabled Then MskOrgCode.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(MskOrgCode, lblReqOrg.Caption & " จาก", txtOrgName) Then
               mLock.UnlockUI
               If MskOrgCode.Enabled Then MskOrgCode.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If
      
   If txtOrgNameTo.Text = "" Then
      If MskOrgCodeTo.Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(MskOrgCodeTo.Text, sOrgCode, sOrgSubCode)
         MskOrgCodeTo.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(MskOrgCodeTo, True, lblReqOrg.Caption & " ถึง") Then
            mLock.UnlockUI
            If MskOrgCodeTo.Enabled Then MskOrgCodeTo.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(MskOrgCodeTo, lblReqOrg.Caption & " ถึง", txtOrgNameTo) Then
               mLock.UnlockUI
               If MskOrgCodeTo.Enabled Then MskOrgCodeTo.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      ElseIf MskOrgCode.Text <> gConstOrgAddressFormat Then
         MskOrgCodeTo.Text = MskOrgCode.Text
         If Not GetOrg_ID(MskOrgCodeTo, lblReqOrg.Caption & " ถึง", txtOrgNameTo) Then
            mLock.UnlockUI
            If MskOrgCodeTo.Enabled Then MskOrgCodeTo.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
    If mskBuyOrgCodeFrom.Text <> gConstOrgFormat Then
      If Not Validate_Org(mskBuyOrgCodeFrom, True, lblBuyOrg.Caption) Then
         mLock.UnlockUI
         If mskBuyOrgCodeFrom.Enabled Then
            mskBuyOrgCodeFrom.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not GetOrg_ID(mskBuyOrgCodeFrom, lblBuyOrg.Caption, txtBuyOrgNameFrom) Then
         mLock.UnlockUI
         If mskBuyOrgCodeFrom.Enabled Then
            mskBuyOrgCodeFrom.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskBuyOrgCodeTo.Text <> gConstOrgFormat Then
      If Not Validate_Org(mskBuyOrgCodeTo, True, lblBuyOrg.Caption & " ถึง") Then
         mLock.UnlockUI
         If mskBuyOrgCodeTo.Enabled Then
            mskBuyOrgCodeTo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not GetOrg_ID(mskBuyOrgCodeTo, lblBuyOrg.Caption & " ถึง", txtBuyOrgNameTo) Then
         mLock.UnlockUI
         If mskBuyOrgCodeTo.Enabled Then
            mskBuyOrgCodeTo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf mskBuyOrgCodeFrom.Text <> gConstOrgFormat Then
      mskBuyOrgCodeTo.Text = mskBuyOrgCodeFrom.Text
      txtBuyOrgNameTo.Text = txtBuyOrgNameFrom.Text
   End If
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'F
      If (Trim$(mskDohNo.Text) = gConstMachineFormat9 And Trim$(txtF104_No.Text) = "" And Trim$(txtF101_No.Text) = "" And _
          Trim$(txtF128_No.Text) = "" And Trim$(txtOrgName.Text) = "" And Trim$(txtOrgNameTo.Text) = "" And _
          Trim$(txtBuyOrgNameFrom.Text) = "" And Trim$(txtBuyOrgNameTo.Text) = "" And _
          Trim$(txtEQ_TypeName.Text) = "" And Trim$(txtF20_no.Text) = "" And Trim$(cboPayStatus.Text) = TOTAL_STATUS And _
          Trim$(cboStatus.Text) = TOTAL_STATUS And Trim$(cboOption.Text) = OPTION_A And mskDate(0).Text = gConstMskDate) Then
         Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         MskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else 'B
      If (Trim$(mskDohNo.Text) = gConstMachineFormat8 And Trim$(txtF104_No.Text) = "" And Trim$(txtF101_No.Text) = "" And _
          Trim$(txtF128_No.Text) = "" And Trim$(txtOrgName.Text) = "") And Trim$(txtBuyOrgNameFrom.Text) = "" And Trim$(txtBuyOrgNameTo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   
  
   
'   If Trim$(MskOrgCodeTo.Text) <> gConstOrgFormat Then
'      If Right$(MskOrgCodeTo.Text, 2) = "ถึง" Then MskOrgCodeTo.Text = Mid$(MskOrgCodeTo.Text, 1, 3) & "-00"
'      If Not Validate_Org(MskOrgCodeTo, , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: MskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
'      If Not LoadDataOrg(MskOrgCodeTo, txtOrgNameTo, "ถึง") Then mLock.UnlockUI: MskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
'   End If
   If Not modUtil.CheckOrgFromTo(MskOrgCode.Text, MskOrgCodeTo.Text, lblReqOrg.Caption, lblReqOrg.Caption & " (ถึง) ") Then
      mLock.UnlockUI
      MskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CheckOrgFromTo(mskBuyOrgCodeFrom.Text, mskBuyOrgCodeTo.Text, lblBuyOrg.Caption, lblBuyOrg.Caption & " (ถึง) ") Then
      mLock.UnlockUI
      If mskBuyOrgCodeFrom.Enabled Then
         mskBuyOrgCodeFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   If Len(Trim$(txtEQ_TypeCodeTo.Text)) > 0 Then
      If Not Len(Trim$(txtEQ_TypeCode.Text)) > 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEqType.Caption & " (จาก)"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEQ_TypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If Len(Trim$(txtEQ_TypeCode.Text)) > 0 Then
      If Not LoadDataEng_id(txtEQ_TypeCode.Text, txtEQ_TypeName.Text, txtEQ_TypeName) Then mLock.UnlockUI: txtEQ_TypeCode.SetFocus: GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEQ_TypeCodeTo.Text)) > 0 Then
      If Not LoadDataEng_id(txtEQ_TypeCodeTo.Text, txtEQ_TypeNameTo.Text, txtEQ_TypeNameTo) Then mLock.UnlockUI: txtEQ_TypeCodeTo.SetFocus: GoTo BEFORE_EXIT
   Else
      If Len(Trim$(txtEQ_TypeCode.Text)) > 0 Then
         txtEQ_TypeCodeTo.Text = txtEQ_TypeCode.Text
         If Not LoadDataEng_id(txtEQ_TypeCodeTo.Text, txtEQ_TypeNameTo.Text, txtEQ_TypeNameTo) Then mLock.UnlockUI: txtEQ_TypeCodeTo.SetFocus: GoTo BEFORE_EXIT
      End If
   End If
   
   If Not modUtil.CheckPartTypeFromTo(txtEQ_TypeCode.Text, txtEQ_TypeCodeTo.Text, lblEqType.Caption, lblEqType.Caption & " (ถึง) ") Then
      mLock.UnlockUI
      txtEQ_TypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDohNo.Text) <> mConstMachineFormat Then
      If Not ValidateDOH(mskDohNo) Then mLock.UnlockUI: mskDohNo.SetFocus: GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, , , "ตั้งแต่วันที่", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(mskDate(1).Text, , , "ถึง", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateRange(mskDate(0).Text, mskDate(1).Text, "ตั้งแต่วันที่", "ถึง") Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(MskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If MskOrgCode = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(MskOrgCode, , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: MskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(MskOrgCode, txtOrgName, "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: MskOrgCode.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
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

   If txt.Name = MskOrgCode.Name Then
      Org_Code = gSASc.SASDGetValue(rcode, "ORG_CODE") & gSASc.SASDGetValue(rcode, "ORG_SUBCODE")
      txtOrgName.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")
   ElseIf txt.Name = MskOrgCodeTo.Name Then
      ORG_CODE_TO = gSASc.SASDGetValue(rcode, "ORG_CODE") & gSASc.SASDGetValue(rcode, "ORG_SUBCODE")
      txtOrgNameTo.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")
   ElseIf txt.Name = mskBuyOrgCodeFrom.Name Then
      txtBuyOrgNameFrom.Text = SASDGetValue(gSASc, rcode, "ORG_NAME")
   ElseIf txt.Name = mskBuyOrgCodeTo.Name Then
      txtBuyOrgNameTo.Text = SASDGetValue(gSASc, rcode, "ORG_NAME")
   End If

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataORG")
   Err.Raise gErrhandler.LastErrNo, "LoadDataORG", gErrhandler.LastErrMsg
End Function


Private Function ValidateDOH(ByVal MskEd As MaskEdBox) As Boolean
On Error GoTo ErrHandle
   Dim sFormat As String
   Dim intLenght As Integer
 
   ValidateDOH = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      'ในเงินทุน
      sFormat = gConstMachineFormat9
      intLenght = 9
   Else
      'นอกเงินทุน
      sFormat = gConstMachineFormat8
      intLenght = 8
   End If
   
   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < intLenght Then
     Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
     GoTo BEFORE_EXIT
   Else
     ValidateDOH = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDOH")
   Err.Raise gErrhandler.LastErrNo, "ValidateDOH", gErrhandler.LastErrMsg
End Function

Private Sub mskOrgCodeTo_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   txtOrgNameTo.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskOrgCodeTo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

 If KeyCode = 13 Then
      If MskOrgCodeTo = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(MskOrgCodeTo, , "ถึง") Then mLock.UnlockUI: MskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(MskOrgCodeTo, txtOrgNameTo, "ถึง") Then mLock.UnlockUI: MskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgCodeTo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_TypeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   txtEQ_TypeName.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtEQ_TypeCode_GotFocus()
On Error GoTo ErrHandle
      Call SetHighLightTextBox(txtEQ_TypeCode)
      
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_TypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Len(Trim$(txtEQ_TypeCode.Text)) <= 0 Then GoTo BEFORE_EXIT
      If Not LoadDataEng_id(txtEQ_TypeCode.Text, txtEQ_TypeName.Text, txtEQ_TypeName) Then mLock.UnlockUI: txtEQ_TypeCode.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtEQ_TypeCodeTo_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   txtEQ_TypeNameTo.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_TypeCodeTo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEQ_TypeCode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_TypeCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Len(Trim$(txtEQ_TypeCodeTo.Text)) <= 0 Then GoTo BEFORE_EXIT
      If Not LoadDataEng_id(txtEQ_TypeCodeTo.Text, txtEQ_TypeNameTo.Text, txtEQ_TypeNameTo) Then mLock.UnlockUI: txtEQ_TypeCodeTo.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCodeTo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_No_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF104_No_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF104_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128_NO_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF128_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function LoadDataEng_id(ByRef sEng_id As String, ByRef sName As String, ByRef ctrl As control) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadDataEng_id = False
   
   sID = Trim$(sEng_id)

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "รหัสเครื่องจักร") Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   If ctrl.Name = txtEQ_TypeName.Name Then
      txtEQ_TypeName.Text = sName
      EQ_CODE = sID
   ElseIf ctrl.Name = txtEQ_TypeNameTo.Name Then
      txtEQ_TypeNameTo.Text = sName
      EQ_CODE_TO = sID
   End If

   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function
Private Function ClearGrid()
On Error GoTo ErrHandle
   
   If MArray.ItemCount <= 0 Then GoTo BEFORE_EXIT

   MArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub txtF20_no_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF20_no_Change")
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

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   MskOrgCode.tabIndex = Index
   Index = Index + 1
   cmdOrgID.tabIndex = Index
   Index = Index + 1
   MskOrgCodeTo.tabIndex = Index
   Index = Index + 1
   cmdOrgIDTo.tabIndex = Index
   Index = Index + 1
   mskBuyOrgCodeFrom.tabIndex = Index
   Index = Index + 1
   cmdBuyOrgFrom.tabIndex = Index
   Index = Index + 1
   mskBuyOrgCodeTo.tabIndex = Index
   Index = Index + 1
   cmdBuyOrgTo.tabIndex = Index
   Index = Index + 1
   txtEQ_TypeCode.tabIndex = Index
   Index = Index + 1
   cmdEq_Type.tabIndex = Index
   Index = Index + 1
   txtEQ_TypeCodeTo.tabIndex = Index
   Index = Index + 1
   cmdEq_TypeTo.tabIndex = Index
   Index = Index + 1
   txtF104_No.tabIndex = Index
   Index = Index + 1
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDate(0).tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdDate(1).tabIndex = Index
   Index = Index + 1
   txtF101_No.tabIndex = Index
   Index = Index + 1
   txtF128_No.tabIndex = Index
   Index = Index + 1
   txtF20_no.tabIndex = Index
   Index = Index + 1
   mskDohNo.tabIndex = Index
   Index = Index + 1
   cmdDohNo.tabIndex = Index
   Index = Index + 1
   cboOption.tabIndex = Index
   Index = Index + 1
   cboStatus.tabIndex = Index
   Index = Index + 1
   cboPayStatus.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   chkToFile.tabIndex = Index
   Index = Index + 1
   cmdToFile.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
'
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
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
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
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



