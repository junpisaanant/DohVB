VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS203 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7320
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11835
   LinkTopic       =   "Form1"
   ScaleHeight     =   7320
   ScaleWidth      =   11835
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetailAccount 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   5520
      TabIndex        =   68
      Top             =   6720
      Width           =   1905
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   59
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   48
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   47
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   46
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   45
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   44
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6735
      Left            =   0
      TabIndex        =   0
      Top             =   -30
      Width           =   11655
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   2
         Top             =   6240
         Width           =   11415
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6480
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5760
            TabIndex        =   10
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   9
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   8
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   7
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   5985
         Left            =   240
         TabIndex        =   1
         Top             =   165
         Width           =   11175
         Begin VB.Frame fraRound 
            BackColor       =   &H00FFFFFF&
            Height          =   435
            Left            =   8865
            TabIndex        =   64
            Top             =   2175
            Width           =   1615
            Begin VB.OptionButton optRoundDown 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ลง"
               Height          =   255
               Left            =   840
               TabIndex        =   66
               Top             =   120
               Width           =   525
            End
            Begin VB.OptionButton optRoundUp 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ขึ้น"
               Height          =   255
               Left            =   60
               TabIndex        =   65
               Top             =   120
               Width           =   585
            End
         End
         Begin EMS.SmartTextBox txtPos 
            Height          =   315
            Left            =   1755
            TabIndex        =   56
            Top             =   4020
            Width           =   3255
            _ExtentX        =   5741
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
         Begin EMS.ComboSelect cboOfficer 
            Height          =   315
            Left            =   1755
            TabIndex        =   55
            Top             =   3660
            Width           =   3285
            _ExtentX        =   5794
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1755
            TabIndex        =   54
            Top             =   780
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Left            =   1755
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   1860
            Width           =   4575
            _ExtentX        =   8070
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
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดการชำระ"
            Height          =   375
            Left            =   8865
            TabIndex        =   49
            Top             =   4800
            Width           =   1845
         End
         Begin EMS.SmartTextBox txtOweDocNo 
            Height          =   315
            Left            =   8865
            TabIndex        =   34
            Top             =   780
            Width           =   2205
            _ExtentX        =   3889
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtInstalmentDocNo 
            Height          =   315
            Left            =   8865
            TabIndex        =   33
            Top             =   1140
            Width           =   2205
            _ExtentX        =   3889
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtOweAmt 
            Height          =   315
            Left            =   8865
            TabIndex        =   32
            Top             =   1500
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtPeriodQty 
            Height          =   315
            Left            =   8865
            TabIndex        =   31
            Top             =   1860
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtPayMonthamt 
            Height          =   315
            Left            =   8865
            TabIndex        =   30
            Top             =   2640
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtPayAmt 
            Height          =   315
            Left            =   8865
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   3720
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            Alignment       =   1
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtBalanceAmt 
            Height          =   315
            Left            =   8865
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   4080
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16711680
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   16711680
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.CommandButton cmdUser 
            Caption         =   "..."
            Height          =   320
            Left            =   4770
            TabIndex        =   27
            Top             =   1140
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2880
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   3300
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   9975
            Style           =   1  'Graphical
            TabIndex        =   23
            Top             =   3360
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDebtorName 
            Height          =   315
            Left            =   1755
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   1140
            Width           =   3000
            _ExtentX        =   5292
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
         Begin EMS.SmartTextBox txtTel 
            Height          =   315
            Left            =   1755
            TabIndex        =   16
            Top             =   2940
            Width           =   3255
            _ExtentX        =   5741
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
         Begin EMS.SmartTextBox txtAddress 
            Height          =   675
            Left            =   1755
            TabIndex        =   15
            Top             =   2205
            Width           =   4575
            _ExtentX        =   8070
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            MultiLine       =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtCardId 
            Height          =   315
            Left            =   1755
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   1500
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   2475
            TabIndex        =   11
            Top             =   780
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2865
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   780
            Width           =   3450
            _ExtentX        =   6085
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1755
            TabIndex        =   25
            Top             =   3300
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
            Left            =   8865
            TabIndex        =   26
            Top             =   3360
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
         Begin EMS.SmartTextBox txtPayLastAmt 
            Height          =   315
            Left            =   8865
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   3000
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            Alignment       =   1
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
         Begin VB.Label Label5 
            BackStyle       =   0  'Transparent
            Caption         =   "ปัดเศษ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8250
            TabIndex        =   67
            Top             =   2265
            Width           =   525
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะลูกหนี้: "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   300
            Left            =   9660
            TabIndex        =   63
            Top             =   300
            Width           =   1410
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ผ่อนชำระงวดสุดท้าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6495
            TabIndex        =   62
            Top             =   3000
            Width           =   2280
         End
         Begin VB.Label lblPosition 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   540
            TabIndex        =   58
            Top             =   4080
            Width           =   1140
         End
         Begin VB.Label lblOfficer 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   945
            TabIndex        =   57
            Top             =   3720
            Width           =   735
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   10560
            TabIndex        =   53
            Top             =   4080
            Width           =   285
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   10560
            TabIndex        =   52
            Top             =   3720
            Width           =   285
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   1080
            TabIndex        =   51
            Top             =   1920
            Width           =   600
         End
         Begin VB.Label lblUnit 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งวด"
            Height          =   195
            Left            =   9615
            TabIndex        =   43
            Top             =   1500
            Width           =   270
         End
         Begin VB.Label lblAmount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค้างชำระทั้งสิ้น"
            Height          =   195
            Left            =   7785
            TabIndex        =   42
            Top             =   4080
            Width           =   990
         End
         Begin VB.Label lblPayment 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชำระแล้วทั้งสิ้น"
            Height          =   195
            Left            =   7740
            TabIndex        =   41
            Top             =   3720
            Width           =   1035
         End
         Begin VB.Label lblPaymentDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เริ่มผ่อนชำระวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7530
            TabIndex        =   40
            Top             =   3360
            Width           =   1245
         End
         Begin VB.Label lblPayMonthamt 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ผ่อนชำระต่องวด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6780
            TabIndex        =   39
            Top             =   2700
            Width           =   1995
         End
         Begin VB.Label lblPeriodQty 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนงวดที่ผ่อนชำระ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7200
            TabIndex        =   38
            Top             =   1860
            Width           =   1575
         End
         Begin VB.Label lblOweAmt 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ตั้งหนี้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7500
            TabIndex        =   37
            Top             =   1560
            Width           =   1275
         End
         Begin VB.Label lblInstalmentDocNo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่สัญญาผ่อนชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7320
            TabIndex        =   36
            Top             =   1200
            Width           =   1455
         End
         Begin VB.Label lblOweDocNo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสือรับสภาพหนี้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7125
            TabIndex        =   35
            Top             =   840
            Width           =   1650
         End
         Begin VB.Label lblDueDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ตั้งหนี้"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   960
            TabIndex        =   22
            Top             =   3360
            Width           =   720
         End
         Begin VB.Label lblTel 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เบอร์โทรศัพท์"
            Height          =   195
            Left            =   705
            TabIndex        =   21
            Top             =   3000
            Width           =   975
         End
         Begin VB.Label lblAddress 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ที่อยู่"
            Height          =   195
            Left            =   1380
            TabIndex        =   20
            Top             =   2205
            Width           =   300
         End
         Begin VB.Label lblCitizenID 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขประจำตัวประชาชน"
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   1560
            Width           =   1560
         End
         Begin VB.Label lblDebtorName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อลูกหนี้"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1065
            TabIndex        =   18
            Top             =   1200
            Width           =   615
         End
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลูกหนี้ของหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   315
            TabIndex        =   13
            Top             =   840
            Width           =   1365
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   60
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS203"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCS203"
Private Const SCREEN_ID = "ACCS203"
Private Const TITLE_NAME = "การบันทึกตั้งลูกหนี้อุบัติเหตุ"

Private Const STATUS_Y As String = "ค้างชำระ"
Private Const STATUS_N As String = "พ้นสภาพหนี้"
Private Const LBLSTATUS_CAPTION As String = "สถานะลูกหนี้ : "

Private m_DEBTOR_ID As String
Private m_DEBTOR_STATUS As String
Private mClsJournal As clsAccJournal

Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private mOrgID As String

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtOrgName.Enabled = False
   txtOrgName.TabStop = False
   
   txtDebtorName.Enabled = False
   txtDebtorName.TabStop = False
      
   txtCardId.Enabled = False
   txtCardId.TabStop = False
   
   txtPosition.Enabled = False
   txtPosition.TabStop = False
   
'   txtPayMonthamt.Enabled = False
'   txtPayMonthamt.TabStop = False
   
   txtAddress.alignment = vbLeftJustify
   txtAddress.InputStyle = eNormal
   txtAddress.MaxLength = 250
   txtAddress.MaxValue = 0
   
   txtTel.alignment = vbLeftJustify
   txtTel.InputStyle = eNormal
   txtTel.MaxLength = 50
   txtTel.MaxValue = 0
   
   txtPos.alignment = vbLeftJustify
   txtPos.InputStyle = eNormal
   txtPos.MaxLength = 100
   txtPos.MaxValue = 0
   
   txtOweDocNo.alignment = vbLeftJustify
   txtOweDocNo.InputStyle = eNormal
   txtOweDocNo.MaxLength = 50
   txtOweDocNo.MaxValue = 0
   
   txtInstalmentDocNo.alignment = vbLeftJustify
   txtInstalmentDocNo.InputStyle = eNormal
   txtInstalmentDocNo.MaxLength = 50
   txtInstalmentDocNo.MaxValue = 0
   
   txtOweAmt.alignment = vbRightJustify
   txtOweAmt.InputStyle = eNumberHasComma
   txtOweAmt.MaxValue = 999999999999#
   
   txtPeriodQty.alignment = vbCenter
   txtPeriodQty.InputStyle = eNumberOnly
   txtPeriodQty.MaxLength = 3
   txtPeriodQty.MaxValue = 0
   
   txtPayMonthamt.alignment = vbRightJustify
   txtPayMonthamt.InputStyle = eCurrency
   txtPayMonthamt.MaxValue = 100000000000000#
   
   txtPayAmt.Enabled = False
   
   txtBalanceAmt.Enabled = False
   txtBalanceAmt.DisableForeColor = &HFF0000
   txtBalanceAmt.ForeColor = &HFF0000
   
   cmdDate(0).TabStop = True
   cmdDate(1).TabStop = True
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setProperty")
   err.Raise gErrhandler.LastErrNo, "setProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   mskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   txtDebtorName.TabIndex = Index
   Index = Index + 1
   cmdUser.TabIndex = Index
   Index = Index + 1
   txtCardId.TabIndex = Index
   Index = Index + 1
   txtPosition.TabIndex = Index
   Index = Index + 1
   txtAddress.TabIndex = Index
   Index = Index + 1
   txtTel.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   cboOfficer.TabIndex = Index
   Index = Index + 1
   txtPos.TabIndex = Index
   Index = Index + 1
   txtOweDocNo.TabIndex = Index
   Index = Index + 1
   txtInstalmentDocNo.TabIndex = Index
   Index = Index + 1
   txtOweAmt.TabIndex = Index
   Index = Index + 1
   txtPeriodQty.TabIndex = Index
   Index = Index + 1
   txtPayMonthamt.TabIndex = Index
   Index = Index + 1
   txtPayLastAmt.TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   txtPayAmt.TabIndex = Index
   Index = Index + 1
   txtBalanceAmt.TabIndex = Index
   Index = Index + 1
   cmdDetail.TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Dim i As Integer
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboOfficer.Clone = gCboOfficer
   cboOfficer.LockLevel = cbsOffice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next obj
   
   cboOfficer.Text = ""
   txtPeriodQty.tag = ""
   
   mskOrg.Text = gConstOrgFormat
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   optRoundDown.value = True
   
   lblStatus.Caption = LBLSTATUS_CAPTION

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   iMode = mode
   If iMode = Ready Then
      If gUser.ORG_ID = mOrgID Then
         If m_DEBTOR_STATUS = ACTIVE_CODE Then
            Call SetMode(Me, iMode)
         Else
            cmdAdd.Visible = True
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdEdit.Visible = False
            cmdEdit.Enabled = False
            cmdDelete.Visible = False
            cmdDelete.Enabled = False
         End If
      Else
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
      End If
   Else
      Call SetMode(Me, iMode)
   End If
   
   Select Case mode
      Case Initial
         mskOrg.Enabled = False
         cmdOrg.Enabled = False
         cmdUser.Enabled = False
         txtAddress.Locked = True
         txtTel.Locked = True
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         cboOfficer.Enabled = False
         txtPos.Locked = True
         txtOweDocNo.Locked = True
         txtInstalmentDocNo.Locked = True
         txtOweAmt.Locked = True
         txtPeriodQty.Locked = True
         fraRound.Enabled = False
         txtPayMonthamt.Locked = True
         mskDate(1).Enabled = False
         cmdDate(1).Enabled = False
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         lblStatus.Visible = False
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
      Case Add
         If gUser.IsOrgCenter Then
            mskOrg.Enabled = True
            cmdOrg.Enabled = True
         Else
            mskOrg.Enabled = False
            cmdOrg.Enabled = False
         End If
         cmdUser.Enabled = True
         txtAddress.Locked = False
         txtTel.Locked = False
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         cboOfficer.Enabled = True
         txtPos.Locked = False
         txtOweDocNo.Locked = False
         txtInstalmentDocNo.Locked = False
         txtOweAmt.Locked = False
         txtPeriodQty.Locked = False
         fraRound.Enabled = True
         txtPayMonthamt.Locked = False
         mskDate(1).Enabled = True
         cmdDate(1).Enabled = True
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         lblStatus.Visible = False
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
      
      Case edit
         mskOrg.Enabled = False
         cmdOrg.Enabled = False
         cmdUser.Enabled = False
         txtAddress.Locked = False
         txtTel.Locked = False
         If val(Unformat_Money(txtPayAmt.Text)) = 0 Then
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
         Else
            mskDate(0).Enabled = False
            cmdDate(0).Enabled = False
         End If
         cboOfficer.Enabled = True
         txtPos.Locked = False
         txtOweDocNo.Locked = False
         txtInstalmentDocNo.Locked = False
         txtOweAmt.Locked = False
         txtPeriodQty.Locked = False
         fraRound.Enabled = True
         txtPayMonthamt.Locked = False
         mskDate(1).Enabled = True
         cmdDate(1).Enabled = True
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
         lblStatus.Visible = True
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
      
      Case Ready
         mskOrg.Enabled = False
         cmdOrg.Enabled = False
         cmdUser.Enabled = False
         txtAddress.Locked = True
         txtTel.Locked = True
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         cboOfficer.Enabled = False
         txtPos.Locked = True
         txtOweDocNo.Locked = True
         txtInstalmentDocNo.Locked = True
         txtOweAmt.Locked = True
         txtPeriodQty.Locked = True
         fraRound.Enabled = False
         txtPayMonthamt.Locked = True
         mskDate(1).Enabled = False
         cmdDate(1).Enabled = False
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
         lblStatus.Visible = True
         cmdDetailAccount.Visible = True
         cmdDetailAccount.Enabled = True
 
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub CalculatePayMonthAmt()
On Error GoTo ErrHandle

   Dim dbl_Amt As Double
   Dim last_dbl_Amt As Double
   Dim k As Double
   
   dbl_Amt = 0
   last_dbl_Amt = 0
   
   If val(Unformat_Money(txtOweAmt.Text)) <> 0 And val(txtPeriodQty.Text) <> 0 Then
      If iMode = Add Then
            If val(txtPeriodQty.Text) = 0 Then
               txtPayMonthamt.Text = ""
               txtPayLastAmt.Text = ""
               GoTo BEFORE_EXIT
            End If
            
            
            If val(Unformat_Money(txtOweAmt.Text)) < val(txtPeriodQty.Text) Then
                  dbl_Amt = Round((val(Unformat_Money(txtOweAmt.Text)) / val(txtPeriodQty.Text)), 2)
                   
            Else
                  k = (val(Unformat_Money(txtOweAmt.Text)) Mod val(txtPeriodQty.Text))
                  dbl_Amt = Fix(val(Unformat_Money(txtOweAmt.Text)) / val(txtPeriodQty.Text))
                  If optRoundUp.value = True And k > 0 Then
                      dbl_Amt = dbl_Amt + 1
                  End If
            End If
                       
            last_dbl_Amt = val(Unformat_Money(txtOweAmt.Text)) - (dbl_Amt * (val(txtPeriodQty.Text) - 1))
            txtPayMonthamt.Text = Format_Money(str(dbl_Amt))
            txtPayLastAmt.Text = Format_Money(str(last_dbl_Amt))
         
      ElseIf iMode = edit Then
            If (val(txtPeriodQty.Text) - val(txtPeriodQty.tag)) = 0 Then
               txtPayMonthamt.Text = ""
               txtPayLastAmt.Text = ""
               GoTo BEFORE_EXIT
            End If
            
             If val(Unformat_Money(txtOweAmt.Text)) < val(txtPeriodQty.Text) Then
                  dbl_Amt = Round(((val(Unformat_Money(txtOweAmt.Text)) - val(Unformat_Money(txtPayAmt.Text))) / (val(txtPeriodQty.Text) - val(txtPeriodQty.tag))), 2)
            Else
                  k = Fix((val(Unformat_Money(txtOweAmt.Text)) - val(Unformat_Money(txtPayAmt.Text))) Mod (val(txtPeriodQty.Text) - val(txtPeriodQty.tag)))
                  dbl_Amt = Fix((val(Unformat_Money(txtOweAmt.Text)) - val(Unformat_Money(txtPayAmt.Text))) / (val(txtPeriodQty.Text) - val(txtPeriodQty.tag)))
                  
                  If optRoundUp.value = True And k > 0 Then
                      dbl_Amt = dbl_Amt + 1
                  End If
            End If
            
            last_dbl_Amt = (val(Unformat_Money(txtOweAmt.Text)) - val(Unformat_Money(txtPayAmt.Text))) - (dbl_Amt * ((val(txtPeriodQty.Text) - val(txtPeriodQty.tag)) - 1))
            
            txtPayMonthamt.Text = Format_Money(str(dbl_Amt))
            txtPayLastAmt.Text = Format_Money(str(last_dbl_Amt))
         End If
   Else
      txtPayMonthamt.Text = ""
      txtPayLastAmt.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculatePayMonthAmt")
   err.Raise gErrhandler.LastErrNo, "CalculatePayMonthAmt", gErrhandler.LastErrMsg
End Sub

Private Sub CalculatePayLastMonthAmt()
On Error GoTo ErrHandle

   Dim dbl_Amt As Double
   Dim k As Double
   Dim period As Double
     
   If val(Unformat_Money(txtOweAmt.Text)) <> 0 And val(txtPeriodQty.Text) <> 0 Then
      If iMode = Add Then
            period = (val(txtPeriodQty.Text) - 1)
            If period = 0 Then period = 1
  
            If val(txtPeriodQty.Text) = 0 And val(Unformat_Money(txtPayMonthamt.Text)) = 0 Then
               txtPayLastAmt.Text = ""
               GoTo BEFORE_EXIT
            End If
            
            dbl_Amt = val(Unformat_Money(txtOweAmt.Text)) - (val(Unformat_Money(txtPayMonthamt.Text)) * period)
            txtPayLastAmt.Text = Format_Money(str(dbl_Amt))
         
      ElseIf iMode = edit Then
            period = ((val(txtPeriodQty.Text) - val(txtPeriodQty.tag)) - 1)
            If period = 0 Then period = 1
            
            If (val(txtPeriodQty.Text) - val(txtPeriodQty.tag)) = 0 Then
               txtPayLastAmt.Text = ""
               GoTo BEFORE_EXIT
            End If
                        
            dbl_Amt = (val(Unformat_Money(txtOweAmt.Text)) - val(Unformat_Money(txtPayAmt.Text))) - (val(Unformat_Money(txtPayMonthamt.Text)) * period)
            txtPayLastAmt.Text = Format_Money(str(dbl_Amt))
         End If
   Else
      txtPayLastAmt.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculatePayLastMonthAmt")
   err.Raise gErrhandler.LastErrNo, "CalculatePayMonthAmt", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim enum_err As Enum_ErrorType
   Dim cls As clsValidateCboOfficer
   Dim lastMonth As Double
   
   Set cls = New clsValidateCboOfficer
   ValidateData = False

   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblORG.Caption) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDebtorName.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblDebtorName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdUser.Visible And cmdUser.Enabled Then
         cmdUser.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(0).Text, lblDueDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboOfficer.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblOfficer.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboOfficer.Visible And cboOfficer.Enabled Then
         cboOfficer.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPos.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblPosition.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPos.Visible And txtPos.Enabled Then
         txtPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOweDocNo.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblOweDocNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtOweDocNo.Visible And txtOweDocNo.Enabled Then
         txtOweDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtInstalmentDocNo.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblInstalmentDocNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtInstalmentDocNo.Visible And txtInstalmentDocNo.Enabled Then
         txtInstalmentDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtOweAmt.Text = "" Then
      MsgBox GetMsg(Missing_Data, lblOweAmt.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtOweAmt.Visible And txtOweAmt.Enabled Then
         txtOweAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If val(Unformat_Money(txtOweAmt.Text)) = 0 Then
      MsgBox "ข้อมูลไม่ถูกต้อง จำนวนเงินที่ตั้งหนี้ต้องมากกว่า 0 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtOweAmt.Visible And txtOweAmt.Enabled Then
         txtOweAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtPeriodQty.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblPeriodQty.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPeriodQty.Visible And txtPeriodQty.Enabled Then
         txtPeriodQty.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If val(txtPeriodQty.Text) < 1 Then
      MsgBox "ข้อมูลไม่ถูกต้อง จำนวนงวดต้องมากกว่า 0 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPeriodQty.Visible And txtPeriodQty.Enabled Then
         txtPeriodQty.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
    If txtPayMonthamt.Text = "" Then
      MsgBox GetMsg(Missing_Data, lblPayMonthamt.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPayMonthamt.Visible And txtPayMonthamt.Enabled Then
         txtPayMonthamt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If val(Unformat_Money(txtPayMonthamt.Text)) = 0 Then
      MsgBox "ข้อมูลไม่ถูกต้อง จำนวนเงินที่ผ่อนชำระต่องวดต้องมากกว่า 0 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPayMonthamt.Visible And txtPayMonthamt.Enabled Then
         txtPayMonthamt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If val(Unformat_Money(txtPayLastAmt.Text)) < 0 Then
      MsgBox "ข้อมูลไม่ถูกต้อง จำนวนเงินที่ชำระต่องวดรวมแล้วมากกว่าจำนวนเงินที่ตั้งหนี้ โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPayMonthamt.Visible And txtPayMonthamt.Enabled Then
         txtPayMonthamt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDueDate.Caption, "วันที่เริ่มผ่อนชำระ", True, True, False, enum_err) Then
      mLock.UnlockUI
      If enum_err = ERR_TYPE_FROM Then
         If mskDate(0).Visible And mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
      Else
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
      
   Call cls.AddCombo(cboOfficer)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LookUpAccJournal() As Boolean
On Error GoTo ErrHandle
   
   
   Dim strBudgetYear As String
   Dim strOrgID As String
   Dim strJournalDate As String
   Dim strJournalDesc As String
   Dim strEfType As String
   Dim strJrFlag As String
   Dim strJrAmt As String
   Dim strRevenueTypeID As String
   Dim strMapAccCode As String
   
   LookUpAccJournal = False
   
   strBudgetYear = GetBudgetYear(mskDate(0).Text)
   strOrgID = mskOrg.tag
   strJournalDate = DateDMY2YMD(mskDate(0).Text)
   If iMode = Add Then
      strJournalDesc = "บันทึกตั้งลูกหนี้อุบัติเหตุของ " & txtDebtorName.Text & " ตามหนังสือรับสภาพหนี้เลขที่ " & txtOweDocNo.Text & " (สัญญาผ่อนชำระเลขที่ " & txtInstalmentDocNo.Text & ")"
   ElseIf iMode = edit Then
      strJournalDesc = "แก้ไขตั้งลูกหนี้อุบัติเหตุของ " & txtDebtorName.Text & " ตามหนังสือรับสภาพหนี้เลขที่ " & txtOweDocNo.Text & " (สัญญาผ่อนชำระเลขที่ " & txtInstalmentDocNo.Text & ")"
   End If
   
   strEfType = "EF18"
   
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize
   
   Call mClsJournal.AddHeader(strBudgetYear, strOrgID, strJournalDate, strJournalDesc, strEfType)
   
   strJrFlag = "D"
   strJrAmt = Unformat_Money(Trim$(txtOweAmt.Text))
   strMapAccCode = "M262"
   Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, "", strMapAccCode, "", "")
   
   strJrFlag = "C"
   strJrAmt = Unformat_Money(Trim$(txtOweAmt.Text))
   strRevenueTypeID = "5"
   Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, "", "", strRevenueTypeID, "")
   
   If iMode = edit Or iMode = Add Then
      If Not mClsJournal.ShowLookUpAccJR Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   LookUpAccJournal = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim fractionFlag As String
         
   GetData = False
      
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ID", m_DEBTOR_ID) Then GoTo BEFORE_EXIT
                  
   If Not modUtil.CallService(gSaSc, "A2_GetFatalityDebtor", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   m_DEBTOR_ID = SASDGetValue(gSaSc, rcode, "DEBTOR_ID")
   mskOrg.Text = Format_Org(SASDGetValue(gSaSc, rcode, "DEBTOR_ORG_FULLCODE"))
   mskOrg.tag = SASDGetValue(gSaSc, rcode, "DEBTOR_ORG_ID")
   mOrgID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   txtOrgName.Text = SASDGetValue(gSaSc, rcode, "DEBTOR_ORG_NAME")
   txtCardId.Text = Format_CardID(SASDGetValue(gSaSc, rcode, "CARD_ID"))
   txtDebtorName.Text = SASDGetValue(gSaSc, rcode, "DEBTOR_NAME")
   txtPosition.Text = SASDGetValue(gSaSc, rcode, "DEBTOR_POS_NAME")
   txtAddress.Text = SASDGetValue(gSaSc, rcode, "DEBTOR_ADDR")
   txtTel.Text = SASDGetValue(gSaSc, rcode, "DEBTOR_TEL")
   mskDate(0).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "INDEBTED_DATE"))
   txtOweDocNo.Text = SASDGetValue(gSaSc, rcode, "OWE_DOC_NO")
   txtInstalmentDocNo.Text = SASDGetValue(gSaSc, rcode, "INSTALMENT_DOC_NO")
   txtOweAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "OWE_AMT"))
   txtPeriodQty.Text = SASDGetValue(gSaSc, rcode, "PERIOD_QTY")
   txtPeriodQty.tag = SASDGetValue(gSaSc, rcode, "OLD_PERIOD")
   txtPayMonthamt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "PAY_MONTH_AMT"))
   txtPayLastAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "LAST_PAY_AMT"))
   mskDate(1).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "START_PAY_DATE"))
   txtPayAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "PAY_AMT"))
   txtBalanceAmt.Text = Format_Money(SASDGetValue(gSaSc, rcode, "BALANCE_AMT"))
   m_DEBTOR_STATUS = SASDGetValue(gSaSc, rcode, "DEBTOR_STATUS")
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   cboOfficer.Text = SASDGetValue(gSaSc, rcode, "REC_NAME")
   txtPos.Text = SASDGetValue(gSaSc, rcode, "REC_POS")
   fractionFlag = SASDGetValue(gSaSc, rcode, "FRACTION_FLAG")
   
   If m_DEBTOR_STATUS = ACTIVE_CODE Then
      lblStatus.Caption = LBLSTATUS_CAPTION & STATUS_Y
   Else
      lblStatus.Caption = LBLSTATUS_CAPTION & STATUS_N
   End If

   If fractionFlag = "U" Then
      optRoundUp.value = True
   Else
      optRoundDown.value = True
   End If
   
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sORG_ID As String
   Dim sDEBTOR_ORG_ID As String
   Dim sCARD_ID As String
   Dim sDEBTOR_ADDR As String
   Dim sDEBTOR_TEL As String
   Dim sINDEBTED_DATE As String
   Dim sOWE_DOC_NO As String
   Dim sINSTALMENT_DOC_NO As String
   Dim sOWE_AMT As String
   Dim sPERIOD_QTY As String
   Dim sPAY_MONTH_AMT As String
   Dim sSTART_PAY_DATE As String
   Dim sREC_NAME As String
   Dim sREC_POS As String
   Dim sFRACTION_FLAG As String
   
   
   InsertData = False

   sORG_ID = gUser.ORG_ID
   sDEBTOR_ORG_ID = mskOrg.tag
   sCARD_ID = UnFormat_CardID(txtCardId.Text)
   sDEBTOR_ADDR = Trim$(txtAddress.Text)
   sDEBTOR_TEL = Trim$(txtTel.Text)
   sINDEBTED_DATE = DateDMY2YMD(mskDate(0).Text)
   sOWE_DOC_NO = Trim$(txtOweDocNo.Text)
   sINSTALMENT_DOC_NO = Trim$(txtInstalmentDocNo.Text)
   sOWE_AMT = Unformat_Money(txtOweAmt.Text)
   sPERIOD_QTY = txtPeriodQty.Text
   sPAY_MONTH_AMT = Unformat_Money(txtPayMonthamt.Text)
   sSTART_PAY_DATE = DateDMY2YMD(mskDate(1).Text)
   sREC_NAME = cboOfficer.Text
   sREC_POS = Trim$(txtPos.Text)
   
   If optRoundUp.value = True Then
      sFRACTION_FLAG = "U"
   Else
      sFRACTION_FLAG = "D"
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ORG_ID", sDEBTOR_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", sCARD_ID) Then GoTo BEFORE_EXIT
   
   If sDEBTOR_ADDR <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ADDR", sDEBTOR_ADDR) Then GoTo BEFORE_EXIT
   End If
   If sDEBTOR_TEL <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_TEL", sDEBTOR_TEL) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "INDEBTED_DATE", sINDEBTED_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OWE_DOC_NO", sOWE_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSTALMENT_DOC_NO", sINSTALMENT_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OWE_AMT", sOWE_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PERIOD_QTY", sPERIOD_QTY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_MONTH_AMT", sPAY_MONTH_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_LAST_MONTH_AMT", Unformat_Money(txtPayLastAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "START_PAY_DATE", sSTART_PAY_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_NAME", sREC_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_POS", sREC_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DESCRIPTION", mClsJournal.GetJournalDesc(1)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FRACTION_FLAG", sFRACTION_FLAG) Then GoTo BEFORE_EXIT
   
   If Not mClsJournal.AddVar_InsAcc(pSASD) Then
      GoTo BEFORE_EXIT
   End If
                  
   If Not modUtil.CallService(gSaSc, "A2_InsFatalityDebtor", pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   m_DEBTOR_ID = SASDGetValue(gSaSc, rcode, "DEBTOR_ID ")
   
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sDEBTOR_ID As String
   Dim sINDEBTED_DATE As String
   Dim sDEBTOR_ADDR As String
   Dim sDEBTOR_TEL As String
   Dim sOWE_DOC_NO As String
   Dim sINSTALMENT_DOC_NO As String
   Dim sOWE_AMT As String
   Dim sPERIOD_QTY As String
   Dim sPAY_MONTH_AMT As String
   Dim sSTART_PAY_DATE As String
   Dim sREC_NAME As String
   Dim sREC_POS As String
    Dim sFRACTION_FLAG As String

   sDEBTOR_ID = m_DEBTOR_ID
   sINDEBTED_DATE = DateDMY2YMD(mskDate(0).Text)
   sDEBTOR_ADDR = Trim$(txtAddress.Text)
   sDEBTOR_TEL = Trim$(txtTel.Text)
   sOWE_DOC_NO = Trim$(txtOweDocNo.Text)
   sINSTALMENT_DOC_NO = Trim$(txtInstalmentDocNo.Text)
   sOWE_AMT = Unformat_Money(txtOweAmt.Text)
   sPERIOD_QTY = Trim$(txtPeriodQty.Text)
   sPAY_MONTH_AMT = Unformat_Money(txtPayMonthamt.Text)
   sSTART_PAY_DATE = DateDMY2YMD(mskDate(1).Text)
   sREC_NAME = cboOfficer.Text
   sREC_POS = Trim$(txtPos.Text)

   If optRoundUp.value = True Then
      sFRACTION_FLAG = "U"
   Else
      sFRACTION_FLAG = "D"
   End If
   
   UpdateData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ID", sDEBTOR_ID) Then GoTo BEFORE_EXIT
   
   If sDEBTOR_ADDR <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ADDR", sDEBTOR_ADDR) Then GoTo BEFORE_EXIT
   End If
   If sDEBTOR_TEL <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_TEL", sDEBTOR_TEL) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "INDEBTED_DATE", sINDEBTED_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OWE_DOC_NO", sOWE_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSTALMENT_DOC_NO", sINSTALMENT_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OWE_AMT", sOWE_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PERIOD_QTY", sPERIOD_QTY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_MONTH_AMT", sPAY_MONTH_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_LAST_MONTH_AMT", Unformat_Money(txtPayLastAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "START_PAY_DATE", sSTART_PAY_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_NAME", sREC_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_POS", sREC_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FRACTION_FLAG", sFRACTION_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DESCRIPTION", mClsJournal.GetJournalDesc(1)) Then GoTo BEFORE_EXIT
   
   If Not mClsJournal.AddVar_InsAcc(pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A2_UpdFatalityDebtor", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
   Dim sDEBTOR_ID As String
   Dim sINDEBTED_DATE As String
   Dim sORG_ID As String
   Dim sDEBTOR_ORG_ID As String
   Dim sREC_NAME As String
   Dim sREC_POS As String
   Dim sJOURNAL_ROW_COUNT As String
   
   DeleteData = False

   sDEBTOR_ID = m_DEBTOR_ID
   sINDEBTED_DATE = DateDMY2YMD(mskDate(0).Text)
   sORG_ID = gUser.ORG_ID
   sDEBTOR_ORG_ID = mskOrg.tag
   sREC_NAME = Trim$(cboOfficer.Text)
   sREC_POS = Trim$(txtPos.Text)
   sJOURNAL_ROW_COUNT = mClsJournal.GetHeaderCount

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ID", sDEBTOR_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INDEBTED_DATE", sINDEBTED_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEBTOR_ORG_ID", sDEBTOR_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_NAME", sREC_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_POS", sREC_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_ROW_COUNT", sJOURNAL_ROW_COUNT) Then GoTo BEFORE_EXIT
   
   If Not mClsJournal.AddVar_InsAcc(pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A2_DelFatalityDebtor", pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub cboOfficer_Change()
On Error GoTo ErrHandle

   txtPos.Text = cboOfficer.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOfficer_Click()
On Error GoTo ErrHandle

   txtPos.Text = cboOfficer.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearData
   
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   
   Call SetLocalMode(Add)
   
   If mskOrg.Visible And mskOrg.Enabled Then
      mskOrg.SetFocus
   ElseIf cmdUser.Visible And cmdUser.Enabled Then
      cmdUser.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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

   If iMode = Add Then
      Call ClearData
      Call SetLocalMode(Initial)
   ElseIf iMode = edit Then
      Call GetData
      Call SetLocalMode(Ready)
   End If
   
   mLock.UnlockUI
   If cmdSearch.Visible And cmdSearch.Enabled Then
      cmdSearch.SetFocus
   End If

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim str_Detail As String

   str_Detail = ""
   
   If MsgBox(GetMsg(Delete_Data_Confirm, str_Detail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LookUpAccJournal Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   Else
      Call ClearData
      Call SetLocalMode(Initial)
   End If
   
   mLock.UnlockUI
   If cmdSearch.Visible And cmdSearch.Enabled Then
      cmdSearch.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailAccount_Click()
On Error GoTo ErrHandle
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm2 = New frmJournalTracking
  If Not frm2.SelectCancel Then
      
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A205"
         frm2.P_DOC_ID = m_DEBTOR_ID
         frm2.P_SERVICE_OPTION = "T"
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   Call SetLocalMode(edit)
   
   If txtOweDocNo.Visible And txtOweDocNo.Enabled Then
      txtOweDocNo.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle

   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg
   If Not OnCmdOrgClick(mskOrg, txtOrgName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LookUpAccJournal Then
      GoTo BEFORE_EXIT
   End If
   
   If iMode = Add Then
      If Not InsertData Then
         GoTo BEFORE_EXIT
      Else
'         txtPayAmt.Text = "-"
'         txtBalanceAmt.Text = txtOweAmt.Text
      End If
   ElseIf iMode = edit Then
      If Not UpdateData Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not GetData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode(Ready)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetProperty
   Call SetTabIndex
   Call InitData
   
   Call SetLocalMode(Initial)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If cmdAdd.Visible And cmdAdd.Enabled Then
      cmdAdd.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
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

'==================================== Button ====================================

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS203_1
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS203_1
   frm.P_DEBTOR_ID = m_DEBTOR_ID
   Load frm
   frm.Show vbModal

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUser_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS143_2
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS143_2
   
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblORG.Caption) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   frm.P_ORG_ID = mskOrg.tag
   frm.P_STATUS = ACTIVE_CODE
   
   Load frm
   frm.Show vbModal

   txtDebtorName.Text = FormatFullName(frm.titleName, frm.firstName, frm.lastName)
   txtCardId.Text = frm.cardId
   txtPosition.Text = frm.PositionName
   
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUser_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS203s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS203s
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECT_CANCEL Then
      m_DEBTOR_ID = frm.P_DEBTOR_ID
      If Not GetData Then
         m_DEBTOR_ID = ""
         Call SetLocalMode(Initial)
         GoTo BEFORE_EXIT
      Else
         Call SetLocalMode(Ready)
      End If
   End If
   
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mClsJournal = Nothing
   Set mLock = Nothing
   Set frmACCS203 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   mskOrg.tag = ""
   txtOrgName.Text = ""
   txtDebtorName.Text = ""
   txtCardId.Text = ""
   txtPosition.Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsOrg
   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRoundDown_Click()
   Call CalculatePayMonthAmt

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRoundDown_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRoundUp_Click()
   Call CalculatePayMonthAmt

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRoundUp_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAddress_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAddress)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInstalmentDocNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtInstalmentDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInstalmentDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOweAmt_Change()
On Error GoTo ErrHandle

   Call CalculatePayMonthAmt

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOweAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOweAmt_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOweAmt)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOweAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOweAmt_LostFocus()
On Error GoTo ErrHandle

   If txtOweAmt.Text <> "" Then
      txtOweAmt.Text = Format_Number(txtOweAmt.Text)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOweAmt_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOweDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOweDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOweDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPayMonthamt_Change()
On Error GoTo ErrHandle

   Call CalculatePayLastMonthAmt

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayMonthamt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPayMonthamt_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPayMonthamt)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayMonthamt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPeriodQty_Change()
On Error GoTo ErrHandle

   Call CalculatePayMonthAmt

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPeriodQty_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPeriodQty_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPeriodQty)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPeriodQty_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPos_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPos)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPos_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTel_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtTel)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTel_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
