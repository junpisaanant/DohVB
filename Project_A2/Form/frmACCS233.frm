VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS233 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "บันทึกรายละเอียดการยึดเงินประกันสัญญา [ACCS254]"
   ClientHeight    =   8355
   ClientLeft      =   0
   ClientTop       =   105
   ClientWidth     =   12405
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8355
   ScaleWidth      =   12405
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   5400
      TabIndex        =   71
      Top             =   6660
      Width           =   1905
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4050
      TabIndex        =   29
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   3
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2700
      TabIndex        =   2
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   1
      Top             =   6660
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6660
      Left            =   0
      TabIndex        =   0
      Top             =   -30
      Width           =   11720
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   90
         TabIndex        =   7
         Top             =   6150
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   8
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
            TabIndex        =   9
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
            TabIndex        =   10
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
            TabIndex        =   11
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
            Left            =   5640
            TabIndex        =   15
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   14
            Top             =   120
            Width           =   885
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Index           =   0
            Left            =   60
            TabIndex        =   12
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5925
         Left            =   120
         TabIndex        =   16
         Top             =   210
         Width           =   11415
         Begin VB.Frame Frame5 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดเอกสารอ้างอิงการรับเงินประกัน"
            Height          =   2205
            Left            =   120
            TabIndex        =   33
            Top             =   2280
            Width           =   11145
            Begin VB.CommandButton cmdChequeNo 
               Caption         =   "..."
               Height          =   320
               Left            =   10635
               TabIndex        =   50
               Top             =   240
               Visible         =   0   'False
               Width           =   375
            End
            Begin VB.CommandButton cmdBaiNO 
               Caption         =   "..."
               Height          =   320
               Left            =   4800
               TabIndex        =   34
               Top             =   300
               Width           =   375
            End
            Begin EMS.SmartTextBox txtDocDate 
               Height          =   315
               Left            =   1650
               TabIndex        =   35
               TabStop         =   0   'False
               Top             =   660
               Width           =   1000
               _ExtentX        =   1773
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
            Begin EMS.SmartTextBox txtDocNo 
               Height          =   315
               Left            =   1650
               TabIndex        =   36
               TabStop         =   0   'False
               Top             =   1020
               Width           =   1620
               _ExtentX        =   2858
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
            Begin EMS.SmartTextBox txtBailTypeDesc 
               Height          =   315
               Left            =   1650
               TabIndex        =   37
               TabStop         =   0   'False
               Top             =   1380
               Width           =   6585
               _ExtentX        =   11615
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
            Begin EMS.SmartTextBox txtRefDOcNO 
               Height          =   315
               Left            =   1650
               TabIndex        =   38
               Top             =   300
               Width           =   3120
               _ExtentX        =   5503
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
            Begin EMS.SmartTextBox txtRcpCrtAmt 
               Height          =   315
               Left            =   1650
               TabIndex        =   39
               TabStop         =   0   'False
               Top             =   1740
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
            Begin EMS.SmartTextBox txtChequeNo 
               Height          =   315
               Left            =   8985
               TabIndex        =   51
               Top             =   240
               Visible         =   0   'False
               Width           =   1620
               _ExtentX        =   2858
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
            Begin EMS.SmartTextBox txtChequeDate 
               Height          =   315
               Left            =   8985
               TabIndex        =   52
               TabStop         =   0   'False
               Top             =   600
               Visible         =   0   'False
               Width           =   1005
               _ExtentX        =   1773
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
            Begin EMS.SmartTextBox txtPayee 
               Height          =   315
               Left            =   8985
               TabIndex        =   55
               TabStop         =   0   'False
               Top             =   960
               Visible         =   0   'False
               Width           =   1515
               _ExtentX        =   2672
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
            Begin EMS.SmartTextBox txtBookBankName 
               Height          =   315
               Left            =   8985
               TabIndex        =   57
               TabStop         =   0   'False
               Top             =   1320
               Visible         =   0   'False
               Width           =   1515
               _ExtentX        =   2672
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
            Begin EMS.SmartTextBox txtChequeAmt 
               Height          =   315
               Left            =   8985
               TabIndex        =   59
               TabStop         =   0   'False
               Top             =   1680
               Visible         =   0   'False
               Width           =   1515
               _ExtentX        =   2672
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
            Begin EMS.SmartTextBox txtRcpBudgetYear 
               Height          =   315
               Left            =   4380
               TabIndex        =   67
               TabStop         =   0   'False
               Top             =   660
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
               Left            =   2820
               TabIndex        =   68
               Top             =   720
               Width           =   1440
            End
            Begin VB.Label Label18 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   10590
               TabIndex        =   61
               Top             =   1740
               Visible         =   0   'False
               Width           =   375
            End
            Begin VB.Label Label22 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จากบัญชี"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8310
               TabIndex        =   60
               Top             =   1380
               Visible         =   0   'False
               Width           =   615
            End
            Begin VB.Label Label21 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8160
               TabIndex        =   58
               Top             =   1740
               Visible         =   0   'False
               Width           =   765
            End
            Begin VB.Label Label20 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จ่ายให้"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8460
               TabIndex        =   56
               Top             =   1020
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
               Left            =   8325
               TabIndex        =   54
               Top             =   660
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
               Left            =   8280
               TabIndex        =   53
               Top             =   300
               Visible         =   0   'False
               Width           =   645
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่รับเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   770
               TabIndex        =   45
               Top             =   720
               Width           =   780
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ใบเสร็จรับเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   185
               TabIndex        =   44
               Top             =   1080
               Width           =   1365
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รายละเอียด"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   735
               TabIndex        =   43
               Top             =   1440
               Width           =   810
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่เอกสารอ้างอิง"
               ForeColor       =   &H000000FF&
               Height          =   195
               Left            =   260
               TabIndex        =   42
               Top             =   360
               Width           =   1290
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเงินประกันฯ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   200
               TabIndex        =   41
               Top             =   1800
               Width           =   1350
            End
            Begin VB.Label Label15 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   195
               Left            =   3360
               TabIndex        =   40
               Top             =   1800
               Width           =   300
            End
         End
         Begin VB.OptionButton optBailFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "คืน"
            Height          =   345
            Index           =   1
            Left            =   2580
            TabIndex        =   32
            Top             =   810
            Width           =   795
         End
         Begin VB.OptionButton optBailFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยืด"
            Height          =   345
            Index           =   0
            Left            =   1755
            TabIndex        =   31
            Top             =   810
            Width           =   795
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2880
            Style           =   1  'Graphical
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   1170
            Width           =   375
         End
         Begin EMS.SmartTextBox txtCreditorName 
            Height          =   315
            Left            =   1755
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   90
            Width           =   3900
            _ExtentX        =   6879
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
         Begin EMS.SmartTextBox txtCreditorAddr 
            Height          =   315
            Left            =   1755
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   450
            Width           =   9480
            _ExtentX        =   16722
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
         Begin EMS.SmartTextBox txtReCrtAmt 
            Height          =   315
            Left            =   1755
            TabIndex        =   22
            Top             =   1530
            Width           =   1620
            _ExtentX        =   2858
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1755
            TabIndex        =   23
            Top             =   1890
            Width           =   9480
            _ExtentX        =   16722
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   1755
            TabIndex        =   24
            Top             =   1170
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
         Begin EMS.SmartTextBox txtRecorePos 
            Height          =   315
            Left            =   7515
            TabIndex        =   46
            Top             =   1170
            Width           =   3720
            _ExtentX        =   6562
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
         Begin EMS.ComboSelect cboRecoreName 
            Height          =   315
            Left            =   7515
            TabIndex        =   47
            Top             =   810
            Width           =   3720
            _ExtentX        =   6562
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
            RoleName        =   "ผู้บันทึกยึดเงิน"
         End
         Begin EMS.SmartTextBox txtCtrBudgetYear 
            Height          =   315
            Left            =   4860
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   1170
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
            Left            =   3495
            TabIndex        =   70
            Top             =   1230
            Width           =   1305
         End
         Begin VB.Label Label23 
            BackStyle       =   0  'Transparent
            Caption         =   $"frmACCS233.frx":0000
            ForeColor       =   &H00000000&
            Height          =   435
            Left            =   150
            TabIndex        =   66
            Top             =   5400
            Width           =   11115
         End
         Begin VB.Label Label6 
            BackStyle       =   0  'Transparent
            Caption         =   $"frmACCS233.frx":00B3
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   65
            Top             =   5160
            Width           =   11145
         End
         Begin VB.Label Label4 
            BackStyle       =   0  'Transparent
            Caption         =   "  1. ยึด     ใช้ในกรณีที่เจ้าหนี้ทำผิดสัญญา หรือไม่นำเงินมาชำระค่าของให้ครบภายในระยะเวลาที่กำหนด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   64
            Top             =   4920
            Width           =   11145
         End
         Begin VB.Label labDescription 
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
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   63
            Top             =   4650
            Width           =   11145
         End
         Begin VB.Label labStatus 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ:"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   9270
            TabIndex        =   62
            Top             =   90
            Width           =   1965
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6705
            TabIndex        =   49
            Top             =   870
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
            Left            =   6300
            TabIndex        =   48
            Top             =   1230
            Width           =   1140
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   585
            TabIndex        =   30
            Top             =   885
            Width           =   1095
         End
         Begin VB.Label lblReDate 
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
            Left            =   765
            TabIndex        =   28
            Top             =   1230
            Width           =   915
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ยึด/คืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   300
            TabIndex        =   27
            Top             =   1590
            Width           =   1380
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   26
            Top             =   1950
            Width           =   675
         End
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Left            =   3495
            TabIndex        =   25
            Top             =   1590
            Width           =   375
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อเจ้าหนี้"
            Height          =   195
            Left            =   1020
            TabIndex        =   20
            Top             =   120
            Width           =   660
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่เจ้าหนี้"
            Height          =   195
            Left            =   915
            TabIndex        =   19
            Top             =   510
            Width           =   765
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   5
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   6
      Top             =   6660
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS233"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS233"
Private Const SCREEN_ID = "ACCS233"
Private Const TITLE_NAME = "บันทึกยึด/คืนเงินหลักประกันสู้ราคา / เงินประกันสัญญาอื่นๆ"

Private Enum OPT_INDEX
   CF = 0
   RP
End Enum

Private mClsJournal As clsAccJournal
Private mLock As ClsLockUI
Private iMode As Enum_ScrMode
Private mCrtReId As String
Private mCrtlId As String
Private mRcpNo As String
Private mCreditorName As String
Private mCreditorAddr As String
Private mOrgID As String
Private mBudgetYear As String
Private bSaved As Boolean
Private mBailType As String
Private mSendFlag As String
Private mCrtSendFlag As String
Private isCheque As Boolean
Private bFrom201 As Boolean
Private bFrom251 As Boolean

Public Event Refresh()

Public Property Let pBailType(val As String)
   mBailType = val
End Property
Public Property Let pCreditorName(val As String)
   mCreditorName = val
End Property
Public Property Let pCreditorAddr(val As String)
   mCreditorAddr = val
End Property
Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property
Public Property Let pOrgId(val As String)
   mOrgID = val
End Property
Public Property Let pCrtId(val As String)
   mCrtlId = val
End Property
Public Property Let pRcpNo(val As String)
   mRcpNo = val
End Property
Public Property Let pCrtReId(val As String)
   mCrtReId = val
End Property
Public Property Let pImode(val As Enum_ScrMode)
   iMode = val
End Property
Public Property Let pFrom201(val As Boolean)
   bFrom201 = val
End Property
Public Property Let pFrom251(val As Boolean)
   bFrom251 = val
End Property

'Added for LstWarning forwarding

Public Function PrepareFromLstWarning() As Boolean
On Error GoTo ErrHandle
   
   PrepareFromLstWarning = False
   
   If Not A2_LstCreditorBailReceipt() Then
      GoTo BEFORE_EXIT
   End If
   
   PrepareFromLstWarning = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrepareFromLstWarning")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

'-------------------------------

Private Sub cboRecoreName_Change()
On Error GoTo ErrHandle
   txtRecorePos.Text = cboRecoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecoreName_Click()
On Error GoTo ErrHandle
   
   txtRecorePos.Text = cboRecoreName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecoreName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecoreName_Clicked()
On Error GoTo ErrHandle

   txtRecorePos.Text = cboRecoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecoreName_Clicked")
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
   optBailFlag(OPT_INDEX.RP).value = True
   mLock.UnlockUI
   optBailFlag(OPT_INDEX.RP).SetFocus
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


   Dim frm As frmACCS233s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS233s
   frm.pBudgetYear = mBudgetYear
   frm.pOrgId = mOrgID
   frm.pCrtId = mCrtlId
   
   If optBailFlag(0).value = True Then
      frm.pSrhFlag = "C"
   Else
      frm.pSrhFlag = "R"
   End If
   
   Load frm
   
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   txtRefDocNo.Text = frm.pRefDocNo
   txtRefDocNo.tag = frm.pCrtBailId
   txtDocDate.Text = frm.pDocDate
   txtRcpBudgetYear.Text = frm.pRcpBudgetYear
   txtDocNo.Text = frm.pDocNo
   txtBailTypeDesc.Text = frm.pBailTypeDesc
   txtReCrtAmt.Text = frm.pBalanceAmt
   txtRcpCrtAmt.Text = frm.pRcpCrtAmt
   
   mSendFlag = frm.pSendFlag
   Call OnRefDocNoChange
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Unload frm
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
      Call GetData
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

Private Function A2_DelCreditorBailRefund() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_DelCreditorBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_DelCreditorBailRefund = True
   bSaved = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_DelCreditorBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_DelCreditorBailRefund", gErrhandler.LastErrMsg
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
   
   If Not A2_DelCreditorBailRefund Then GoTo BEFORE_EXIT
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
         frm2.P_DOC_TYPE = "A209"
         frm2.P_DOC_ID = mCrtReId
         frm2.P_SERVICE_OPTION = frm.serviceOption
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
   Call CheckSendFlag
   
   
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
   If Not bFrom251 Then
      If bSaved Then
         frmACCS232.RefreshData (IIf(optBailFlag(0).value, 2, 1))
      End If
   Else
      frmACCS251.FrmMainMenu = bFrom201
      Call Openform_Child(frmACCS251)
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
   
   If Not optBailFlag(0).value And Not optBailFlag(1).value Then
      MsgBox GetMsg(Missing_Data, "ประเภทรายการ (ยึด หรือ คืน)"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate.Text, "วันที่บันทึก", True, True) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   

      
'   If mSendFlag <> "S" Or Not optBailFlag(OPT_INDEX.RP).value Then
'      If Not AccValidate_Number(txtReCrtAmt.Text, "จำนวนเงินที่ยึด/คืน", True, True) Then
'         mLock.UnlockUI
'         txtReCrtAmt.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   'if
   If iMode = Add Then
'      If StrToDbl(txtReCrtAmt.Text) > StrToDbl(txtBalanceAmt.tag) Then
'         MsgBox GetMsg(Invalid_Data, "จำนวนเงินที่ยึด/คืน ", " [ต้องไม่มากกว่าจำนวนเงินประกันฯ คงเหลือ] "), vbExclamation, MSG_TITLE_EXCLAMATION
'         mLock.UnlockUI
'         If ChkSetFocus(txtReCrtAmt) Then txtReCrtAmt.SetFocus
'         GoTo BEFORE_EXIT
'      End If

   Else
'      If StrToDbl(txtReCrtAmt.Text) > StrToDbl(txtBalanceAmt.tag) Then
'         MsgBox GetMsg(Invalid_Data, "จำนวนเงินที่ยึด/คืน ", " [ต้องไม่มากกว่าจำนวนเงินประกันฯ คงเหลือ]"), vbExclamation, MSG_TITLE_EXCLAMATION
'         mLock.UnlockUI
'         If ChkSetFocus(txtReCrtAmt) Then txtReCrtAmt.SetFocus
'         GoTo BEFORE_EXIT
'      End If
   
   End If
   If Not AccValidate_Lengh(cboRecoreName.Text, "ชื่อผู้บันทึก", 1, 100, True) Then
      mLock.UnlockUI
      cboRecoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
    If Not AccValidate_Lengh(txtRecorePos.Text, "ตำแหน่งผู้บันทึก", 1, 100, True) Then
      mLock.UnlockUI
      txtRecorePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
    If Not AccValidate_Lengh(txtRemark.Text, "หมายเหตุ", 1, 250, False) Then
      mLock.UnlockUI
      txtRemark.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRefDocNo.Text, "เลขที่เอกสารอ้งอิง", 1, 40, True) Then
      mLock.UnlockUI
      txtRefDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtRefDocNo.tag = "" Then
      If Not A2_LstCreditorBailReceipt Then
         mLock.UnlockUI
         txtRefDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date_Compare(mskDate.Text, txtDocDate.Text, lblReDate.Caption, "วันที่รับเงิน", DATECMP_LESSER) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mSendFlag = "S" And optBailFlag(OPT_INDEX.RP).value Then
   
      If Not AccValidate_Lengh(txtChequeNo.Text, "เลขที่เช็ค", 1, 10, True) Then
         mLock.UnlockUI
         cmdChequeNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If txtChequeNo.tag = "" Then
         If Not A2_LstChequeForRefund Then
            mLock.UnlockUI
            cmdChequeNo.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      
      
      If Not AccValidate_Date_Compare(mskDate.Text, txtChequeDate.Text, "วันที่บันทึก", "วันที่เช็ค", DATECMP_LESSER) Then
         mLock.UnlockUI
         mskDate.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If StrToDbl(txtReCrtAmt.Text) <> StrToDbl(txtChequeAmt.Text) Then
         MsgBox GetMsg(Invalid_Data, "จำนวนเงิน (เลขที่เช็ค)", " [จำนวนเงิน (เลขที่เช็ค) ต้องเท่ากับ จำนวนเงินประกันฯ]"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         cmdChequeNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
   End If
   
   
   
   Call cls.AddCombo(cboRecoreName)
   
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
   If optBailFlag(OPT_INDEX.CF).value Then
      jrDesc = "ยึดเงิน "
   Else
      jrDesc = "คืนเงิน "
   End If
   jrDesc = jrDesc & txtBailTypeDesc.Text & " ของ " & mCreditorName & " อ้างอิงเอกสารเลขที่ " & txtRefDocNo.Text
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize(A2_LstCBRefundJR)



   Call mClsJournal.AddHeader(mBudgetYear, gUser.ORG_ID, DateDMY2YMD(mskDate), "", "")
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_FLAG", IIf(optBailFlag(OPT_INDEX.CF).value, "CF", "RP")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", mSendFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", txtChequeNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_AMT", Unformat_Money(txtReCrtAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_RE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_ID", txtRefDocNo.tag) Then GoTo BEFORE_EXIT
   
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
      If Not A2_InsCreditorBailRefund Then GoTo BEFORE_EXIT
   Else
      If Not A2_UpdCreditorBailRefund Then GoTo BEFORE_EXIT
   End If
   
   Call GetData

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
   
   If Not A2_LstCreditorBailRefund Then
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
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_RE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   
   
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_FLAG", IIf(optBailFlag(OPT_INDEX.CF).value, "CF", "RP")) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_RE_ID", mCrtReId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_ID", txtRefDocNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_RE_ID", mCrtReId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_AMT", Unformat_Money(txtReCrtAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_NAME", Trim$(cboRecoreName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_POS", Trim$(txtRecorePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   
   

   If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", mSendFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", txtChequeNo.tag) Then GoTo BEFORE_EXIT
   
   If iMode = Add Or iMode = edit Then If Not mClsJournal.AddVar_InsAcc(pSASD, iMode = Add) Then GoTo BEFORE_EXIT
   
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ADdvar")
   err.Raise gErrhandler.LastErrNo, "ADdvar", gErrhandler.LastErrMsg
End Function

Private Function A2_InsCreditorBailRefund() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsCreditorBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mCrtReId = gSaSc.SASDGetValue(rcode, "CRT_BAIL_RE_ID")
   A2_InsCreditorBailRefund = True
   bSaved = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsCreditorBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_InsCreditorBailRefund", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdCreditorBailRefund() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_UpdCreditorBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_UpdCreditorBailRefund = True
   bSaved = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdCreditorBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_UpdCreditorBailRefund", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS234
   Set frm = New frmACCS234
   frm.pBudgetYear = mBudgetYear
   frm.pOrgId = mOrgID
   frm.pCrtId = mCrtlId
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   mCrtReId = frm.pCrtBailReid
   
   Call GetData
   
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
   
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal
   optBailFlag(0).Enabled = bVal
   optBailFlag(1).Enabled = bVal
   txtReCrtAmt.Enabled = False
   cboRecoreName.Enabled = bVal
   txtRecorePos.Locked = Not bVal
   txtRemark.Locked = Not bVal
   txtRefDocNo.Locked = Not bVal
   cmdBaiNO.Enabled = bVal
   
   If mOrgID <> gUser.ORG_ID Then
      cmdAdd.Visible = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
   End If
      
   If Not bVal Then
      cmdChequeNo.Enabled = False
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
      If ctrl.name <> txtCreditorName.name And ctrl.name <> txtCreditorAddr.name Then Call ClearControlData(ctrl)
   Next ctrl
   
   txtRefDocNo.tag = ""
   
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
               
               txtRefDocNo.Locked = True
               cmdBaiNO.Enabled = False
               optBailFlag(0).Enabled = False
               optBailFlag(1).Enabled = False
               Call CheckSendFlag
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
   
   If mCrtSendFlag = "S" Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      labStatus.Caption = "สถานะ: นำส่งเงินแล้ว"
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
   Call mLock.LockFilling
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   cboRecoreName.Clone = gCboOfficer
   cboRecoreName.LockLevel = cbsOffice
   optBailFlag(0).TabStop = True
   optBailFlag(1).TabStop = True
   i = 0
   optBailFlag(0).tabIndex = i: i = i + 1
   optBailFlag(1).tabIndex = i: i = i + 1
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   Call SetSmartTextBoxProperty(txtReCrtAmt, i, True, eCurrency)
   Call SetCtrlProperty(cboRecoreName, i)
   Call SetSmartTextBoxProperty(txtRecorePos, i, , , 100)
   Call SetSmartTextBoxProperty(txtRemark, i, , , 250)
   
   Call SetSmartTextBoxProperty(txtRefDocNo, i, , , 40)
   Call SetCtrlProperty(cmdBaiNO, i)
   Call SetSmartTextBoxProperty(txtDocDate, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtRcpBudgetYear, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtDocNo, i, True, , , Align_Left)
   Call SetSmartTextBoxProperty(txtBailTypeDesc, i, True, , , Align_Left)
   Call SetSmartTextBoxProperty(txtRcpCrtAmt, i, True, eCurrency)
   'txtChequeNo.TabIndex = i: i = i + 1: txtChequeNo.MaxLength = 10
   Call SetSmartTextBoxProperty(txtChequeNo, i, True, , 10, Align_Left)
   Call SetCtrlProperty(cmdChequeNo, i)
   Call SetSmartTextBoxProperty(txtChequeDate, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtPayee, i, True, , , Align_Left)
   Call SetSmartTextBoxProperty(txtBookBankName, i, True, , , Align_Left)
   Call SetSmartTextBoxProperty(txtChequeAmt, i, True, eCurrency)
      
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)
      
   txtCreditorAddr.Text = mCreditorAddr
   txtCreditorName.Text = mCreditorName
      
   
'ประเภทรายการ
'RP = คืนเงินประกัน
'CF = ยึดเงินประกัน
   isCheque = False
   
   If iMode = Add Then
      Call SetIMode(iMode)
      optBailFlag(OPT_INDEX.RP).value = True
   Else
      Call GetData
   End If
   
   Call mLock.UnLockFilling
   Call CheckSendFlag
   
BEFORE_EXIT:
   Call mLock.UnLockFilling
   Exit Sub
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate)

    If Trim$(mskDate.Text) <> gConstMskDate Then
        txtCtrBudgetYear.Text = GetBudgetYear(mskDate.Text)
    Else
        txtCtrBudgetYear.Text = ""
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
        txtCtrBudgetYear.Text = GetBudgetYear(mskDate.Text)
    Else
        txtCtrBudgetYear.Text = ""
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

Private Sub CheckSendFlag()
On Error GoTo ErrHandle
   If mLock.IsFilling Then GoTo BEFORE_EXIT
   
   If (mSendFlag = "S" And optBailFlag(OPT_INDEX.RP).value) Or (isCheque And (iMode = edit)) Then
      cmdChequeNo.Enabled = (iMode = Add Or iMode = edit)
      lblChequeNo.ForeColor = vbBlue
      txtReCrtAmt.Locked = True
   Else
      txtReCrtAmt.Locked = Not (iMode = Add Or iMode = edit)
      cmdChequeNo.Enabled = False
      lblChequeNo.ForeColor = vbBlack
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckSendFlag")
   err.Raise gErrhandler.LastErrNo, "CheckSendFlag", gErrhandler.LastErrMsg
End Sub

Private Sub OnRefDocNoChange(Optional bClearChequeNo As Boolean = True)
On Error GoTo ErrHandle
   
   If bClearChequeNo Then txtChequeNo.Text = ""
   
   txtChequeNo.tag = ""
   txtChequeDate.Text = ""
   txtPayee.Text = ""
   txtBookBankName.Text = ""
   txtChequeAmt.Text = ""
   
   Call CheckSendFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnRefDocNoChange")
   err.Raise gErrhandler.LastErrNo, "OnRefDocNoChange", gErrhandler.LastErrMsg
End Sub

Private Sub optBailFlag_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then txtRefDocNo.Text = ""
   
   Call OnRefDocNoChange(True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optBailFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_Change()
On Error GoTo ErrHandle
   
   Call OnRefDocNoChange(False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call A2_LstChequeForRefund
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtRefDocNo.tag = ""
   txtDocDate.Text = ""
   txtRcpBudgetYear.Text = ""
   txtDocNo.Text = ""
   txtBailTypeDesc.Text = ""
   txtRcpCrtAmt.Text = ""
   mSendFlag = ""
   txtReCrtAmt.Text = ""
   
   Call OnRefDocNoChange
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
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
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   Call A2_LstCreditorBailReceipt
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDOcNO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function A2_LstCreditorBailRefund() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sDohNo As String
   Dim bailDesc As String
   
   Dim pData() As String

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", mCrtlId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_RE_ID", mCrtReId) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstCreditorBailRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
  
      
   txtRefDocNo.Text = gSaSc.SASDGetValue(rcode, "REF_DOC_NO")
   txtRefDocNo.tag = gSaSc.SASDGetValue(rcode, "CRT_BAIL_ID")
   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   txtDocNo.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   txtBailTypeDesc.tag = gSaSc.SASDGetValue(rcode, "BAIL_TYPE")
   
   bailDesc = gSaSc.SASDGetValue(rcode, "BAIL_TYPE_DESC")
   sDohNo = gSaSc.SASDGetValue(rcode, "DOH_NO")
   txtBailTypeDesc.Text = bailDesc & IIf(sDohNo <> "", " ของเครื่องจักรกลหมายเลข " & Format_Machine(sDohNo), "")
   
   txtReCrtAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "CRT_AMT"))
   txtRcpCrtAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_CRT_AMT"))
   
   cboRecoreName.Text = gSaSc.SASDGetValue(rcode, "REC_NAME")
   txtRecorePos.Text = gSaSc.SASDGetValue(rcode, "REC_POS")
   mskDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CRT_BAIL_RE_DATE"))
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "REMARK")
   mCrtReId = gSaSc.SASDGetValue(rcode, "CRT_BAIL_RE_ID")
   mBailType = gSaSc.SASDGetValue(rcode, "BAIL_TYPE")
   mCrtSendFlag = gSaSc.SASDGetValue(rcode, "CRT_SEND_FLAG")
   mSendFlag = mCrtSendFlag
   txtRcpBudgetYear.Text = gSaSc.SASDGetValue(rcode, "RCP_BUDGET_YEAR")
   txtCtrBudgetYear.Text = gSaSc.SASDGetValue(rcode, "CRT_BUDGET_YEAR")
   
   If gSaSc.SASDGetValue(rcode, "BAIL_FLAG") = "RP" Then
      optBailFlag(OPT_INDEX.RP).value = True
      optBailFlag(OPT_INDEX.CF).value = False
   ElseIf gSaSc.SASDGetValue(rcode, "BAIL_FLAG") = "CF" Then
      optBailFlag(OPT_INDEX.CF).value = True
      optBailFlag(OPT_INDEX.RP).value = False
   End If
   
   mCrtReId = gSaSc.SASDGetValue(rcode, "CRT_BAIL_RE_ID")
   txtChequeNo.Text = gSaSc.SASDGetValue(rcode, "CHEQUE_NO")
   txtChequeNo.tag = gSaSc.SASDGetValue(rcode, "A3_CHEQUE_ID")
   txtChequeDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CHEQUE_DATE"))
   txtPayee.Text = gSaSc.SASDGetValue(rcode, "PAYEE")
   txtBookBankName.Text = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NAME")
   txtChequeAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "CHEQUE_AMT"))

   txtCreateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtUpdateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   
   If txtChequeNo.tag <> "" Then
      isCheque = True
   Else
      isCheque = False
   End If
   
   A2_LstCreditorBailRefund = True
   
   
BEFORE_EXIT:

   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstCreditorBailRefund")
   err.Raise gErrhandler.LastErrNo, "A2_LstCreditorBailRefund", gErrhandler.LastErrMsg
End Function

Private Function A2_LstCreditorBailReceipt() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim srhFlag As String
   Dim sDohNo As String
   Dim bailDesc As String
   
   If Not bFrom251 Then
      If Not AccValidate_Lengh(txtRefDocNo.Text, "เลขที่เอกสารอ้างอิง", 1, 40, True) Then
         mLock.UnlockUI
         txtRefDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If optBailFlag(0).value = True Then
         srhFlag = "C"
      Else
         srhFlag = "R"
      End If
   Else
      srhFlag = "R"
   End If
     
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", mCrtlId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "G") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SHR_FLAG", srhFlag) Then GoTo BEFORE_EXIT
   
   If Not bFrom251 Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtRefDocNo.Text) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRcpNo) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A2_LstCreditorBailReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "เลขที่เอกสารอ้างอิง") Then GoTo BEFORE_EXIT
   
   txtRefDocNo.Text = gSaSc.SASDGetValue(rcode, "REF_DOC_NO")
   txtRefDocNo.tag = gSaSc.SASDGetValue(rcode, "CRT_BAIL_ID")
   txtDocNo.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   txtRcpBudgetYear.Text = gSaSc.SASDGetValue(rcode, "RCP_BUDGET_YEAR")
   
   bailDesc = gSaSc.SASDGetValue(rcode, "BAIL_TYPE_DESC")
   sDohNo = gSaSc.SASDGetValue(rcode, "DOH_NO")
   txtBailTypeDesc.Text = bailDesc & IIf(sDohNo <> "", " ของเครื่องจักรกลหมายเลข " & Format_Machine(sDohNo), "")
   
   txtRcpCrtAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_CRT_AMT"))
   txtReCrtAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "BALANCE_AMT"))
   mSendFlag = gSaSc.SASDGetValue(rcode, "SEND_STATUS")
   
   A2_LstCreditorBailReceipt = True
   
   If Not bFrom251 Then
      Call OnRefDocNoChange
   End If
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstCreditorBailReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_LstCreditorBailReceipt", gErrhandler.LastErrMsg
End Function



Private Function A2_LstChequeForRefund() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   If Not AccValidate_Lengh(txtChequeNo.Text, "", 1, 10, True) Then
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


