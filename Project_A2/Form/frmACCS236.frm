VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS236 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7200
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   5400
      TabIndex        =   66
      Top             =   6690
      Width           =   1905
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   33
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   32
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6660
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11720
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเลขที่ใบเสร็จรับเงินประกันตัวลูกจ้าง"
         Height          =   1635
         Left            =   120
         TabIndex        =   35
         Top             =   2880
         Width           =   11205
         Begin EMS.SmartTextBox txtChequeAmt 
            Height          =   315
            Left            =   7500
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   1080
            Visible         =   0   'False
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtBookBankName 
            Height          =   315
            Left            =   10590
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   690
            Visible         =   0   'False
            Width           =   495
            _ExtentX        =   873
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
         Begin EMS.SmartTextBox txtPayee 
            Height          =   315
            Left            =   9240
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   690
            Visible         =   0   'False
            Width           =   495
            _ExtentX        =   873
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
         Begin EMS.SmartTextBox txtChequeDate 
            Height          =   315
            Left            =   7500
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   690
            Visible         =   0   'False
            Width           =   1125
            _ExtentX        =   1984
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
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Left            =   7500
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   300
            Visible         =   0   'False
            Width           =   1605
            _ExtentX        =   2831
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
         Begin VB.CommandButton cmdBaiNO 
            Caption         =   "..."
            Height          =   320
            Left            =   4860
            TabIndex        =   37
            Top             =   330
            Width           =   375
         End
         Begin VB.CommandButton cmdChequeNo 
            Caption         =   "..."
            Height          =   320
            Left            =   9105
            TabIndex        =   36
            Top             =   300
            Visible         =   0   'False
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocDate 
            Height          =   315
            Left            =   2310
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   720
            Width           =   1095
            _ExtentX        =   1931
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
         Begin EMS.SmartTextBox txtRcpNo 
            Height          =   315
            Left            =   2310
            TabIndex        =   40
            Top             =   330
            Width           =   2535
            _ExtentX        =   4471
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
         Begin EMS.SmartTextBox txtBalanceEmpAmt 
            Height          =   315
            Left            =   2310
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   1110
            Width           =   1620
            _ExtentX        =   2858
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
         Begin EMS.SmartTextBox txtEmpBudgetYear 
            Height          =   315
            Left            =   5160
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   720
            Width           =   675
            _ExtentX        =   1191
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
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณที่รับเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3620
            TabIndex        =   65
            Top             =   780
            Width           =   1440
         End
         Begin VB.Label Label11 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Left            =   9420
            TabIndex        =   53
            Top             =   1080
            Visible         =   0   'False
            Width           =   300
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6660
            TabIndex        =   52
            Top             =   1080
            Visible         =   0   'False
            Width           =   765
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จากบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9900
            TabIndex        =   51
            Top             =   690
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จ่ายให้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8700
            TabIndex        =   50
            Top             =   690
            Visible         =   0   'False
            Width           =   465
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เช็ค"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6825
            TabIndex        =   49
            Top             =   690
            Visible         =   0   'False
            Width           =   600
         End
         Begin VB.Label lblChequeNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6780
            TabIndex        =   48
            Top             =   360
            Visible         =   0   'False
            Width           =   645
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินประกันฯ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   885
            TabIndex        =   45
            Top             =   1170
            Width           =   1350
         End
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Left            =   3980
            TabIndex        =   44
            Top             =   1170
            Width           =   300
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1455
            TabIndex        =   42
            Top             =   780
            Width           =   780
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบเสร็จรับเงิน"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   870
            TabIndex        =   41
            Top             =   390
            Width           =   1365
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   2775
         Left            =   45
         TabIndex        =   15
         Top             =   150
         Width           =   11565
         Begin VB.OptionButton optBailFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยืด"
            Height          =   345
            Index           =   0
            Left            =   2070
            TabIndex        =   34
            Top             =   930
            Width           =   795
         End
         Begin VB.OptionButton optBailFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "คืน"
            Height          =   345
            Index           =   1
            Left            =   2895
            TabIndex        =   46
            Top             =   930
            Width           =   795
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   3120
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   1320
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEmployeeName 
            Height          =   315
            Left            =   2025
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   570
            Width           =   3810
            _ExtentX        =   6720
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
         Begin EMS.SmartTextBox txtEmployeePos 
            Height          =   315
            Left            =   7230
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   570
            Width           =   4005
            _ExtentX        =   7064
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
         Begin EMS.SmartTextBox txtEmpAmt 
            Height          =   315
            Left            =   2025
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   1680
            Width           =   1620
            _ExtentX        =   2858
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   630
            Left            =   2025
            TabIndex        =   20
            Top             =   2040
            Width           =   9210
            _ExtentX        =   16245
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   2025
            TabIndex        =   21
            Top             =   1320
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
         Begin EMS.SmartTextBox txtRecordPos 
            Height          =   315
            Left            =   7230
            TabIndex        =   22
            Top             =   1680
            Width           =   4005
            _ExtentX        =   7064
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
         Begin EMS.ComboSelect cboRecordName 
            Height          =   315
            Left            =   7230
            TabIndex        =   23
            Top             =   1320
            Width           =   4005
            _ExtentX        =   7064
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
            RoleName        =   "ผู้บันทึก"
         End
         Begin EMS.SmartTextBox txtRefBudgetYear 
            Height          =   315
            Left            =   5040
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   1320
            Width           =   795
            _ExtentX        =   1402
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label lblCtrBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบฯ ที่ยึด / คืน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3640
            TabIndex        =   63
            Top             =   1380
            Width           =   1305
         End
         Begin VB.Label labStatus 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ: "
            ForeColor       =   &H000000FF&
            Height          =   225
            Left            =   8340
            TabIndex        =   58
            Top             =   180
            Width           =   2895
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   855
            TabIndex        =   39
            Top             =   1005
            Width           =   1095
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   6540
            TabIndex        =   31
            Top             =   630
            Width           =   600
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อลูกจ้าง/พนักงานราชการ"
            Height          =   195
            Left            =   90
            TabIndex        =   30
            Top             =   630
            Width           =   1860
         End
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Left            =   3690
            TabIndex        =   29
            Top             =   1740
            Width           =   375
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1275
            TabIndex        =   28
            Top             =   2040
            Width           =   675
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ยึด/คืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   570
            TabIndex        =   27
            Top             =   1740
            Width           =   1380
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ยึด / คืน"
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
            Left            =   1035
            TabIndex        =   26
            Top             =   1373
            Width           =   915
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6405
            TabIndex        =   25
            Top             =   1380
            Width           =   735
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6000
            TabIndex        =   24
            Top             =   1740
            Width           =   1140
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   90
         TabIndex        =   6
         Top             =   6150
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   7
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
            Left            =   6360
            TabIndex        =   8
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
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   90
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
            TabIndex        =   10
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Index           =   0
            Left            =   60
            TabIndex        =   14
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Index           =   1
            Left            =   2760
            TabIndex        =   13
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   12
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   11
            Top             =   120
            Width           =   675
         End
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   $"frmACCS236.frx":0000
         Height          =   465
         Left            =   240
         TabIndex        =   61
         Top             =   5370
         Width           =   11265
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "  1. ยึด     ใช้ในกรณีที่ลูกจ้างทำผิดสัญญาจ้าง จึงมีการเลิกจ้างและยึดเงินประกัน"
         Height          =   195
         Left            =   240
         TabIndex        =   60
         Top             =   5130
         Width           =   11265
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "คำอธิบาย"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   59
         Top             =   4860
         Width           =   11265
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   4
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2700
      TabIndex        =   3
      Top             =   6690
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   2
      Top             =   6690
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6690
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4050
      TabIndex        =   0
      Top             =   6690
      Width           =   1300
   End
End
Attribute VB_Name = "frmACCS236"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS236"
Private Const SCREEN_ID = "ACCS236"
Private Const TITLE_NAME = "บันทึกยึด/คืนเงินประกันตัวลูกจ้าง"
Private mClsJournal As clsAccJournal
Private mLock As ClsLockUI
Private iMode As Enum_ScrMode

Private mEmpReId As String
Private mEmpId As String
Private mEmpBBID As String
Private mEmployeeName As String
Private mEmployeePos As String
Private mOrgID As String
Private mBudgetYear As String
Private bSaved As Boolean
Private mBailFlag As String
Private mSendFlag As String
Private mEmpSendFlag As String
Private mStatus As String
Private mTmpMoney As Double

Public Property Let pBailFlag(val As String)
   mBailFlag = val
End Property

Public Property Let pEmployeeName(val As String)
   mEmployeeName = val
End Property

Public Property Let pEmployeePos(val As String)
   mEmployeePos = val
End Property

Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Let pOrgId(val As String)
   mOrgID = val
End Property

Public Property Let pEmpId(val As String)
   mEmpId = val
End Property

Public Property Let pEmpBbId(val As String)
   mEmpBBID = val
End Property

Public Property Let pEmpReId(val As String)
   mEmpReId = val
End Property

Public Property Let pImode(val As Enum_ScrMode)
   iMode = val
End Property

Private Sub cboRecordName_Change()
On Error GoTo ErrHandle

   txtRecordPos.Text = cboRecordName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecordName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecordName_Click()
On Error GoTo ErrHandle
   
   txtRecordPos.Text = cboRecordName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecordName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecordName_Clicked()
On Error GoTo ErrHandle

   txtRecordPos.Text = cboRecordName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecordName_Clicked")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetIMode(Add)
   mLock.UnlockUI
   
   mTmpMoney = 0
   
   If optBailFlag(1).Visible And optBailFlag(1).Enabled Then
      optBailFlag(1).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBaiNO_Click()
On Error GoTo ErrHandle


   Dim frm As frmACCS235s
   Dim sDocNo As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS235s
   frm.pBudgetYear = mBudgetYear
   frm.pOrgId = mOrgID
   frm.pEmpBbId = mEmpBBID
   
   If optBailFlag(0).value = True Then
      frm.pEmpBailFlag = "CF"
   Else
      frm.pEmpBailFlag = "RP"
   End If
   
   Load frm

   frm.Show vbModal

   If frm.pCancel Then GoTo BEFORE_EXIT
   
   txtRcpNo.Text = frm.pRefDocNo
   mEmpId = frm.pEmpId
   txtDocDate.Text = frm.pDocDate
   txtEmpAmt.Text = frm.pBalanceAmt
   txtBalanceEmpAmt.Text = frm.pEmpAmt
   mSendFlag = frm.pSendFlag
   txtEmpBudgetYear.Text = frm.pEmpBugetYear
   
   If mSendFlag = "S" And optBailFlag(1).value Then
      cmdChequeNo.Enabled = True
      lblChequeNo.ForeColor = CONST_TEXT_BLUE
   Else
      cmdChequeNo.Enabled = False
      lblChequeNo.ForeColor = CONST_TEXT_BLACK
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBaiNO_Click")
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
      Call SetIMode(Initial)
   Else
      If Not A2_LstEmployeeBailRefund Then
         GoTo BEFORE_EXIT
      End If
      Call SetIMode(Ready)
   End If
   
   lblChequeNo.ForeColor = CONST_TEXT_BLACK
   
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

Private Function A2_DelEmployeeBailRefund() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_DelEmployeeBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_DelEmployeeBailRefund = True
   bSaved = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_DelEmployeeBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_DelEmployeeBailRefund", gErrhandler.LastErrMsg
End Function

Private Sub cmdChequeNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call mLock.LockFilling
   Dim frm As frmACCS233c
   Set frm = New frmACCS233c
   
   frm.pOrgId = mOrgID
   Load frm
   
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
         
   txtChequeNo.Text = frm.pChequeNo
   txtChequeNo.tag = frm.pChequeId
   txtChequeDate.Text = frm.pChequeDate
   txtChequeAmt.Text = frm.pChequeAmt
   txtPayee.Text = frm.pPayee
   txtBookBankName.Text = frm.pBookbankName
   
BEFORE_EXIT:
   Unload frm
   Call mLock.UnLockFilling
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Unload frm
   Call mLock.UnLockFilling
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChequeNo_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   If Not A2_DelEmployeeBailRefund Then GoTo BEFORE_EXIT
   bSaved = True
   Call SetIMode(Initial)
   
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

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A210"
         frm2.P_DOC_ID = mEmpReId
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetIMode(edit)
   mLock.UnlockUI
   
   If mSendFlag = "S" And optBailFlag(1).value Then
      cmdChequeNo.Enabled = False
      lblChequeNo.ForeColor = CONST_TEXT_BLACK
   Else
      cmdChequeNo.Enabled = False
      lblChequeNo.ForeColor = CONST_TEXT_BLACK
   End If
   
   If txtRemark.Visible And txtRemark.Enabled Then
      txtRemark.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   cmdExit.Enabled = False
   If bSaved Then
      frmACCS235.RefreshData (IIf(optBailFlag(0).value, 2, 1))
   End If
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   
   Set cls = New clsValidateCboOfficer
   
   If Not AccValidate_Date(mskDate.Text, "วันที่บันทึก", True, True) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
    If Not AccValidate_Lengh(txtRemark.Text, "หมายเหตุ", 1, 250, False) Then
      mLock.UnlockUI
      If txtRemark.Visible And txtRemark.Enabled Then
         txtRemark.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Lengh(cboRecordName.Text, "ชื่อผู้บันทึก", 1, 100, True) Then
      mLock.UnlockUI
      If cboRecordName.Visible And cboRecordName.Enabled Then
         cboRecordName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRecordPos.Text, "ตำแหน่งผู้บันทึก", 1, 100, True) Then
      mLock.UnlockUI
      If txtRecordPos.Visible And txtRecordPos.Enabled Then
         txtRecordPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRcpNo.Text, "เลขที่ใบเสร็จรับเงิน", 1, 20, True) Then
      mLock.UnlockUI
      If txtRcpNo.Visible And txtRcpNo.Enabled Then
         txtRcpNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mEmpId = "" Then
      If Not A2_LstEmployeeBailReceipt Then
         mLock.UnlockUI
         If txtRcpNo.Visible And txtRcpNo.Enabled Then
            txtRcpNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date_Compare(mskDate.Text, txtDocDate.Text, "วันที่บันทึก", "วันที่รับเงิน", DATECMP_LESSER) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
   
   If mSendFlag = "S" And optBailFlag(1).value Then
   
      If txtChequeNo.tag = "" Then
         If Not A2_LstChequeForRefund Then
            mLock.UnlockUI
            If cmdChequeNo.Visible And cmdChequeNo.Enabled Then
               cmdChequeNo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      
      If Not AccValidate_Date_Compare(mskDate.Text, txtChequeDate.Text, "วันที่บันทึก", "วันที่เช็ค", DATECMP_LESSER) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If StrToDbl(txtEmpAmt.Text) <> StrToDbl(txtChequeAmt.Text) Then
         MsgBox GetMsg(Invalid_Data, "จำนวนเงินที่ยึด/คืน", " ต้องเท่ากับ จำนวนเงิน(เช็ค)"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdChequeNo.Visible And cmdChequeNo.Enabled Then
            cmdChequeNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
   End If
   
   Call cls.AddCombo(cboRecordName)
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
   
   ValidateData = True
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function PrepareJournal() As Boolean
On Error GoTo ErrHandle
   Dim jrDesc As String
   Dim pSASD As Long
   Dim strEfType As String
   Dim dataMode As String
   
   If optBailFlag(0).value Then
      strEfType = "EF18"
   Else
      If mSendFlag = "S" Then
         strEfType = "EF1"
      Else
         strEfType = "EF6"
      End If
   End If
   
   If iMode = Add Then
        dataMode = "I"
   ElseIf iMode = edit Then
        dataMode = "U"
   End If
   
   jrDesc = "ยึดเงินประกันตัวลูกจ้างของ " & txtEmployeeName.Text & "  ประจำปีงบประมาณ " & mBudgetYear & " อ้างอิงเอกสารรับเงินประกันเลขที่ " & txtRcpNo.Text & " จำนวนเงินที่ยึด คือ " & txtEmpAmt.Text
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize(A2_LstEMPRefundJR)
   
   Call mClsJournal.AddHeader(mBudgetYear, gUser.ORG_ID, DateDMY2YMD(mskDate.Text), jrDesc, strEfType)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_FLAG", IIf(optBailFlag(0).value, "CF", "RP")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", txtChequeNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_AMT", Unformat_Money(txtEmpAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_RE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_ID", mEmpId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATA_MODE", dataMode) Then GoTo BEFORE_EXIT
   
   If Not mClsJournal.AddVar_A2_LstCBRefundJR(pSASD) Then GoTo BEFORE_EXIT
  
   If Not mClsJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   PrepareJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrepareJournal")
   err.Raise gErrhandler.LastErrNo, "PrepareJournal", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not PrepareJournal Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not A2_InsEmployeeBailRefund Then GoTo BEFORE_EXIT
   Else
      If Not A2_UpdEmployeeBailRefund Then GoTo BEFORE_EXIT
   End If
   
   Call GetData
   
   lblChequeNo.ForeColor = CONST_TEXT_BLACK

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

Private Sub GetData()
On Error GoTo ErrHandle
   
   If Not A2_LstEmployeeBailRefund Then
      Call SetIMode(Initial)
   Else
      Call SetIMode(Ready)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Getdata")
   err.Raise gErrhandler.LastErrNo, "Getdata", gErrhandler.LastErrMsg
End Sub

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Dim strEfType As String
   
   If optBailFlag(0).value Then
      strEfType = "EF18"
   Else
      If mSendFlag = "S" Then
         strEfType = "EF1"
      Else
         strEfType = "EF6"
      End If
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_RE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_ID", mEmpId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_RE_ID", mEmpReId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_AMT", Unformat_Money(txtEmpAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_NAME", Trim$(cboRecordName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_POS", Trim$(txtRecordPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", Trim$(txtChequeNo.tag)) Then GoTo BEFORE_EXIT
   
   If optBailFlag(0).value Then
      If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_FLAG", "CF") Then GoTo BEFORE_EXIT
   ElseIf optBailFlag(1).value Then
      If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_FLAG", "RP") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", mSendFlag) Then GoTo BEFORE_EXIT
   
'   If iMode = Add Or iMode = edit Then
   If Not mClsJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   If iMode = Add Or iMode = edit Then
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_ROW_COUNT", mClsJournal.GetHeaderCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "EF_TYPE[0]", strEfType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DESCRIPTION[0]", mClsJournal.GetJournalDesc(1)) Then GoTo BEFORE_EXIT
   End If
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ADdvar")
   err.Raise gErrhandler.LastErrNo, "ADdvar", gErrhandler.LastErrMsg
End Function

Private Function A2_InsEmployeeBailRefund() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsEmployeeBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mEmpReId = gSaSc.SASDGetValue(rcode, "EMP_BAIL_RE_ID")
   A2_InsEmployeeBailRefund = True
   bSaved = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsEmployeeBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_InsEmployeeBailRefund", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdEmployeeBailRefund() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_UpdEmployeeBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_UpdEmployeeBailRefund = True
   bSaved = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdEmployeeBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_UpdEmployeeBailRefund", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS237
   Set frm = New frmACCS237
   frm.pBudgetYear = mBudgetYear
   frm.pOrgId = mOrgID
   frm.pEmpBbId = mEmpBBID
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   mEmpReId = frm.pEmpReId
   mEmpId = frm.pEmpId
   
   mskDate.Text = frm.pEmpBailReDate
   cboRecordName.Text = frm.pRecoreName
   txtRecordPos.Text = frm.pRecorePos
   txtRemark.Text = frm.pRemark
   
   txtRcpNo.Text = frm.pDocNo
   txtDocDate.Text = frm.pDocDate
   txtBalanceEmpAmt.Text = frm.pAmt
   
   txtEmpAmt.Text = frm.pEmpAmt
   txtCreateUser.Text = frm.pCreateUser
   txtCreateDate.Text = frm.pCreateDate
   txtUpdateUser.Text = frm.pUpdateUser
   txtUpdateDate.Text = frm.pUpdateDate
   
   txtChequeNo.Text = frm.pChequeNo
   txtChequeNo.tag = frm.pA3ChequeID
   txtChequeDate.Text = frm.pChequeDate
   txtChequeAmt.Text = frm.pChequeAmt
   txtPayee.Text = frm.pPayee
   txtBookBankName.Text = frm.pBookbankName
   mBailFlag = frm.pEmpBailFlag
   mEmpSendFlag = frm.pEmpSendFlag
   mStatus = frm.pStatus
   txtRefBudgetYear.Text = frm.pRefBudgetYear
   txtEmpBudgetYear.Text = frm.pEmpBudgetYear
      
   If mBailFlag = "CF" Then
      optBailFlag(0).value = True
      optBailFlag(1).value = False
   Else
      optBailFlag(0).value = False
      optBailFlag(1).value = True
   End If
   
   Call SetIMode(Ready)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   Call Refresh_Tab_Control(Me)

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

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
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
      
   Call SetUI
   SendKeys "{Tab}"
   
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

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle
   
   optBailFlag(0).Enabled = bVal
   optBailFlag(1).Enabled = bVal
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal
   cboRecordName.Enabled = bVal
   txtRecordPos.Locked = Not bVal
   txtRemark.Locked = Not bVal
   txtRcpNo.Locked = Not bVal
   cmdBaiNO.Enabled = bVal
   
   If Not bVal Then
      cmdChequeNo.Enabled = False
   End If
   
   If optBailFlag(1).value And mSendFlag <> "R" And iMode = edit Then
      cmdChequeNo.Enabled = True
   End If
   
   If mOrgID <> gUser.ORG_ID Then
      cmdAdd.Visible = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
   Dim ctrl As control
   
   For Each ctrl In Me.Controls
      If ctrl.name <> txtEmployeeName.name And ctrl.name <> txtEmployeePos.name Then Call ClearControlData(ctrl)
   Next ctrl
   
   txtRcpNo.tag = ""
   txtChequeNo.tag = ""
   mSendFlag = ""
   mBailFlag = ""
   mStatus = ""
   mTmpMoney = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetIMode(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   iMode = sMode
   Call SetMode(Me, sMode)
   Select Case sMode
      Case Initial
            Call ClearField
            Call EnableControl(False)
            cmdDetail.Visible = False
            cmdDetail.Enabled = False
            
      Case Add, edit
            Call EnableControl(True)
            If sMode = edit Then
               mskDate.Enabled = False
               cmdDate.Enabled = False
               optBailFlag(0).Enabled = False
               optBailFlag(1).Enabled = False
               txtRcpNo.Locked = True
               cmdBaiNO.Enabled = False
            Else
               Call ClearField
            End If
            cmdDetail.Visible = False
            cmdDetail.Enabled = False
            
      Case Ready
            Call EnableControl(False)
            cmdDetail.Visible = True
            cmdDetail.Enabled = True
            
   End Select
   
    If mEmpSendFlag = "S" Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      labStatus.Caption = "สถานะ:  นำส่งเงินแล้ว"
   Else
       labStatus.Caption = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetIMode")
   err.Raise gErrhandler.LastErrNo, "SetIMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle

   Dim i As Integer
   Set mClsJournal = New clsAccJournal
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   cboRecordName.Clone = gCboOfficer
   cboRecordName.LockLevel = cbsOffice
   
   Call SetCtrlProperty(optBailFlag(0), i)
   Call SetCtrlProperty(optBailFlag(1), i)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   Call SetCtrlProperty(txtEmpAmt, i)
   Call SetSmartTextBoxProperty(txtRemark, i, , , 250)
   Call SetCtrlProperty(cboRecordName, i)
   Call SetSmartTextBoxProperty(txtRecordPos, i, , , 100)
   
   Call SetSmartTextBoxProperty(txtRcpNo, i, , , 20)
   Call SetCtrlProperty(cmdBaiNO, i)
   Call SetCtrlProperty(txtChequeNo, i)
   Call SetCtrlProperty(cmdChequeNo, i)
   Call SetCtrlProperty(txtDocDate, i)
   Call SetCtrlProperty(txtChequeDate, i)
   Call SetCtrlProperty(txtBalanceEmpAmt, i)
   Call SetCtrlProperty(txtPayee, i)
   Call SetCtrlProperty(txtBookBankName, i)
   Call SetCtrlProperty(txtChequeAmt, i)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)
      
   txtEmployeeName.Text = mEmployeeName
   txtEmployeePos.Text = mEmployeePos
   
   If iMode = Add Then
      Call SetIMode(iMode)
      optBailFlag(1).value = vbChecked
   Else
      Call GetData
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate)

    If Trim$(mskDate.Text) <> gConstMskDate Then
        txtRefBudgetYear.Text = GetBudgetYear(mskDate.Text)
    Else
        txtRefBudgetYear.Text = ""
    End If
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change()
On Error GoTo ErrHandle

    If Trim$(mskDate.Text) <> gConstMskDate Then
        txtRefBudgetYear.Text = GetBudgetYear(mskDate.Text)
    Else
        txtRefBudgetYear.Text = ""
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

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optBailFlag_Click(Index As Integer)
On Error GoTo ErrHandle

    If iMode = Add Then txtRcpNo.Text = ""
   
   If optBailFlag(0).value Then
      cmdChequeNo.Enabled = False
      txtChequeNo.Text = ""
      txtChequeNo.tag = ""
      txtChequeDate.Text = ""
      txtChequeAmt.Text = ""
      txtPayee.Text = ""
      txtBookBankName.Text = ""
      lblChequeNo.ForeColor = CONST_TEXT_BLACK
      
   ElseIf optBailFlag(1).value Then
      If mSendFlag = "S" Then
         cmdChequeNo.Enabled = False
         lblChequeNo.ForeColor = CONST_TEXT_BLUE

      Else
         cmdChequeNo.Enabled = False
         lblChequeNo.ForeColor = CONST_TEXT_BLACK
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optBailFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_Change()
On Error GoTo ErrHandle

   txtChequeNo.tag = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle

   mEmpId = ""
   txtDocDate.Text = ""
   txtBalanceEmpAmt.Text = ""
   txtEmpAmt.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDOcNO_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not A2_LstEmployeeBailReceipt Then
      mLock.UnlockUI
      If txtRcpNo.Visible And txtRcpNo.Enabled Then
         txtRcpNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mSendFlag = "S" And optBailFlag(1).value Then
      cmdChequeNo.Enabled = True
      lblChequeNo.ForeColor = CONST_TEXT_BLUE
   Else
      cmdChequeNo.Enabled = False
      lblChequeNo.ForeColor = CONST_TEXT_BLACK
   End If

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function A2_LstEmployeeBailRefund() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   Dim pData() As String

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BB_ID", mEmpBBID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_RE_ID", mEmpReId) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_LstEmployeeBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
  
   txtRcpNo.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   mEmpId = gSaSc.SASDGetValue(rcode, "EMP_BAIL_ID")
   mEmpReId = gSaSc.SASDGetValue(rcode, "EMP_BAIL_RE_ID")
   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   
   
   txtEmpAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "CF_EMP_AMT"))
   txtBalanceEmpAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "EMP_AMT"))
   cboRecordName.Text = gSaSc.SASDGetValue(rcode, "REC_NAME")
   txtRecordPos.Text = gSaSc.SASDGetValue(rcode, "REC_POS")
   mskDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "EMP_BAIL_RE_DATE"))
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "REMARK")
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   mEmpSendFlag = gSaSc.SASDGetValue(rcode, "EMP_SEND_FLAG")
   mSendFlag = mEmpSendFlag
   mBailFlag = gSaSc.SASDGetValue(rcode, "EMP_BAIL_FLAG")
   
   If mBailFlag = "CF" Then
      optBailFlag(0).value = True
      optBailFlag(1).value = False
   Else
      optBailFlag(0).value = False
      optBailFlag(1).value = True
   End If
   
   mStatus = gSaSc.SASDGetValue(rcode, "STATUS")
   txtChequeNo.Text = gSaSc.SASDGetValue(rcode, "CHEQUE_NO")
   txtChequeNo.tag = gSaSc.SASDGetValue(rcode, "A3_CHEQUE_ID")
   txtChequeDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CHEQUE_DATE"))
   txtPayee.Text = gSaSc.SASDGetValue(rcode, "PAYEE")
   txtBookBankName.Text = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NAME")
   txtChequeAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "CHEQUE_AMT"))
   txtEmpBudgetYear.Text = gSaSc.SASDGetValue(rcode, "EMP_BUDGET_YEAR")
   txtRefBudgetYear.Text = gSaSc.SASDGetValue(rcode, "REF_BUDGET_YEAR")
   
   If txtChequeNo.tag <> "" Then
      mSendFlag = "S"
   Else
      mSendFlag = "R"
   End If

   
   A2_LstEmployeeBailRefund = True
BEFORE_EXIT:

   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstEmployeeBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_LstEmployeeBailRefund", gErrhandler.LastErrMsg
End Function

Private Function A2_LstEmployeeBailReceipt() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim blFlag As String
   pSASD = gSaSc.SASDAlloc
   
   If Not AccValidate_Lengh(txtRcpNo.Text, "เลขที่ใบเสร็จรับเงิน", 1, 20, True) Then
      mLock.UnlockUI
      txtRcpNo.SetFocus
      GoTo BEFORE_EXIT
   End If
    
   If optBailFlag(0).value = True Then
      blFlag = "CF"
   Else
     blFlag = "RP"
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BB_ID", mEmpBBID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtRcpNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_FLAG", blFlag) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_LstEmployeeBailReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mEmpId = gSaSc.SASDGetValue(rcode, "EMP_BAIL_ID")
   txtRcpNo.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   txtEmpAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "BALANCE_AMT"))
   txtBalanceEmpAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "EMP_AMT"))
   mSendFlag = gSaSc.SASDGetValue(rcode, "SEND_STATUS")
   
   
   A2_LstEmployeeBailReceipt = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstEmployeeBailReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_LstEmployeeBailReceipt", gErrhandler.LastErrMsg
End Function

Private Function A2_LstChequeForRefund() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   If Not AccValidate_Lengh(txtChequeNo.Text, "เลขที่เช็ค", 1, 10, True) Then
      mLock.UnlockUI
      If ChkSetFocus(txtChequeNo) Then txtChequeNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO", txtChequeNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_LstChequeForRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "เลขที่เช็ค") Then GoTo BEFORE_EXIT
   
   
   txtChequeNo.Text = gSaSc.SASDGetValue(rcode, "CHEQUE_NO")
   txtChequeNo.tag = gSaSc.SASDGetValue(rcode, "CHEQUE_ID")
   txtChequeDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CHEQUE_DATE"))
   txtPayee.Text = gSaSc.SASDGetValue(rcode, "PAYEE")
   txtChequeAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "CHEQUE_AMT"))
   txtBookBankName.Text = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NAME")
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstChequeForRefund")
   err.Raise gErrhandler.LastErrNo, "A2_LstChequeForRefund", gErrhandler.LastErrMsg
End Function

Private Sub txtRcpNo_Change()
On Error GoTo ErrHandle
   txtRcpNo.tag = ""
   txtDocDate.Text = ""
   txtBalanceEmpAmt.Text = ""
   txtEmpAmt.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   Call A2_LstEmployeeBailReceipt
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
