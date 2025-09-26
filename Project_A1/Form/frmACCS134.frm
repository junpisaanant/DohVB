VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS134 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7290
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7290
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExport 
      Caption         =   "Upload แบบฟอร์ม"
      Height          =   375
      Left            =   7200
      TabIndex        =   30
      Top             =   6705
      Width           =   1650
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "Download แบบฟอร์ม"
      Height          =   375
      Left            =   5520
      TabIndex        =   29
      Top             =   6705
      Width           =   1650
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   28
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   27
      Top             =   6705
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   34
      Top             =   -90
      Width           =   11715
      Begin VB.OptionButton optMidYear 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ระหว่างปี"
         Height          =   255
         Left            =   3345
         TabIndex        =   2
         Top             =   405
         Width           =   915
      End
      Begin VB.OptionButton optYearly 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประจำปี"
         Height          =   255
         Left            =   2370
         TabIndex        =   1
         Top             =   405
         Value           =   -1  'True
         Width           =   870
      End
      Begin VB.CommandButton cmdUpload 
         Caption         =   "Upload รายงานคำขอประมาณการฯ"
         Height          =   375
         Left            =   8820
         TabIndex        =   24
         Top             =   5790
         Width           =   2775
      End
      Begin VB.CommandButton cmdDownload 
         Caption         =   "Download รายงานคำขอประมาณการฯ"
         Height          =   375
         Left            =   5910
         TabIndex        =   23
         Top             =   5790
         Width           =   2865
      End
      Begin VB.CommandButton cmdPrintReq 
         Caption         =   "พิมพ์รายงานคำขอประมาณการรายจ่าย"
         Height          =   375
         Left            =   3000
         TabIndex        =   22
         Top             =   5790
         Width           =   2865
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประมาณการรายจ่าย"
         Height          =   1755
         Left            =   5640
         TabIndex        =   51
         Top             =   150
         Width           =   5985
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียด"
            Height          =   375
            Left            =   4005
            TabIndex        =   11
            Top             =   1000
            Width           =   1515
         End
         Begin EMS.SmartTextBox txtPerson 
            Height          =   315
            Left            =   945
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   230
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtOperate 
            Height          =   315
            Left            =   4005
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   230
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtInvest 
            Height          =   315
            Left            =   945
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   600
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtTotal 
            Height          =   315
            Left            =   945
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1355
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtOtherExp 
            Height          =   315
            Left            =   4005
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   600
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtOtherInvest 
            Height          =   315
            Left            =   945
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   980
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin VB.Label lblOtherInvestB 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Left            =   2535
            TabIndex        =   69
            Top             =   1025
            Width           =   330
         End
         Begin VB.Label lblOtherInvest 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "งบลงทุนอื่น"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   110
            TabIndex        =   68
            Top             =   1025
            Width           =   780
         End
         Begin VB.Label lblOtherExpB 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Left            =   5595
            TabIndex        =   66
            Top             =   645
            Width           =   330
         End
         Begin VB.Label lblOtherExp 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "งบรายจ่ายอื่น"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3000
            TabIndex        =   65
            Top             =   645
            Width           =   930
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Left            =   2535
            TabIndex        =   60
            Top             =   1400
            Width           =   330
         End
         Begin VB.Label lblTotal 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   565
            TabIndex        =   59
            Top             =   1400
            Width           =   285
         End
         Begin VB.Label lblInv 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "งบลงทุน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   300
            TabIndex        =   57
            Top             =   645
            Width           =   570
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Left            =   2535
            TabIndex        =   56
            Top             =   645
            Width           =   330
         End
         Begin VB.Label lblOperate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "งบดำเนินงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2985
            TabIndex        =   55
            Top             =   275
            Width           =   945
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Left            =   5595
            TabIndex        =   54
            Top             =   275
            Width           =   330
         End
         Begin VB.Label lblPerson 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "งบบุคลากร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   53
            Top             =   275
            Width           =   750
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Left            =   2535
            TabIndex        =   52
            Top             =   275
            Width           =   330
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประมาณการรายได้"
         Height          =   795
         Left            =   120
         TabIndex        =   48
         Top             =   705
         Width           =   5445
         Begin EMS.SmartTextBox txtIncome 
            Height          =   315
            Left            =   1110
            TabIndex        =   4
            Top             =   270
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Left            =   3150
            TabIndex        =   50
            Top             =   315
            Width           =   330
         End
         Begin VB.Label lblIncome 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายได้  "
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   510
            TabIndex        =   49
            Top             =   315
            Width           =   555
         End
      End
      Begin VB.CommandButton cmdPrintCal 
         Caption         =   "พิมพ์รายงานการคำนวณต้นทุนผลผลิต"
         Height          =   375
         Left            =   90
         TabIndex        =   21
         Top             =   5790
         Width           =   2865
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1065
         Left            =   90
         TabIndex        =   45
         Top             =   4650
         Width           =   11535
         Begin EMS.SmartTextBox txtRatioPer 
            Height          =   315
            Left            =   1500
            TabIndex        =   14
            Top             =   600
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   100
            MaxLength       =   6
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
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   7300
            TabIndex        =   16
            Top             =   600
            Width           =   1355
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   1500
            TabIndex        =   13
            Top             =   240
            Width           =   5055
            _ExtentX        =   8916
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtRatioOpr 
            Height          =   315
            Left            =   5100
            TabIndex        =   15
            Top             =   600
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   100
            MaxLength       =   6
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
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   10110
            TabIndex        =   20
            Top             =   600
            Width           =   1335
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   10100
            TabIndex        =   18
            Top             =   600
            Width           =   1350
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   8700
            TabIndex        =   17
            Top             =   600
            Width           =   1355
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   8700
            TabIndex        =   19
            Top             =   600
            Width           =   1355
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            Height          =   195
            Index           =   1
            Left            =   6630
            TabIndex        =   61
            Top             =   660
            Width           =   120
         End
         Begin VB.Label lblRatioOpr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สัดส่วนงบดำเนินงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3585
            TabIndex        =   62
            Top             =   630
            Width           =   1440
         End
         Begin VB.Label Label12 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            Height          =   255
            Index           =   0
            Left            =   3030
            TabIndex        =   58
            Top             =   645
            Width           =   555
         End
         Begin VB.Label lblRatio 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สัดส่วนงบบุคลากร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   47
            Top             =   645
            Width           =   1245
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงานหลัก "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   420
            TabIndex        =   46
            Top             =   240
            Width           =   1035
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   35
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   43
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   42
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   41
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   40
            Top             =   60
            Width           =   735
         End
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1245
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   375
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin GridEX20.GridEX grdData 
         Height          =   2625
         Left            =   90
         TabIndex        =   12
         Top             =   2010
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   4630
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS134.frx":0000
         FormatStyle(2)  =   "frmACCS134.frx":015C
         FormatStyle(3)  =   "frmACCS134.frx":020C
         FormatStyle(4)  =   "frmACCS134.frx":02C0
         FormatStyle(5)  =   "frmACCS134.frx":0398
         FormatStyle(6)  =   "frmACCS134.frx":0450
         FormatStyle(7)  =   "frmACCS134.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS134.frx":0550
      End
      Begin EMS.SmartTextBox txtEstimateNo 
         Height          =   315
         Left            =   4860
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   375
         Width           =   690
         _ExtentX        =   1217
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   870
         TabIndex        =   5
         Top             =   1560
         Width           =   4680
         _ExtentX        =   8255
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   250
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
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   64
         Top             =   1590
         Width           =   675
      End
      Begin VB.Label lblEstimateNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4335
         TabIndex        =   63
         Top             =   420
         Width           =   435
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ "
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   150
         TabIndex        =   44
         Top             =   435
         Width           =   1035
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   26
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   25
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   31
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   33
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   32
      Top             =   6705
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS134"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS134"
Private Const SCREEN_ID = "ACCS134"
Private Const TITLE_NAME = "คำนวณต้นทุนผลผลิตและจัดทำประมาณการรายจ่าย"
Private rpt As clsReport
Private mErrCode As Long

Private Enum COL
   C_MAIN_ORG = 0
   C_RATIO_PER
   C_RATIO_OPR
   C_BUDGET_YEAR_DETAIL
   C_COUNT
End Enum

Private Enum DCOL
   C_BUDGET_TYPE_NAME = 0
   C_EXP_NAME
   C_AMOUNT
   
   C_EXP_ID
   C_BUDGET_TYPE
   
   C_COUNT
End Enum

Private tmpGridRow As Long
Private totalData As Long
Private pData() As String
Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode
Private m_BUDGET_YEAR As String
Private sMsgFileId As String
Private sFormFileId As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private blnEOF As Boolean

Private mEstimateID As String
Private mCArrDetail As CgrdArray

Private Enum enum_ClearScr_Level
   Clear_After_Estimate_No = 0
   Clear_After_Option
   Clear_After_BudgetYear
   Clear_All
End Enum

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
   Call SetCtrlProperty(optYearly, i)
   Call SetCtrlProperty(optMidYear, i)
   
   Call SetSmartTextBoxProperty(txtEstimateNo, i, , eNumberOnly)
   Call SetSmartTextBoxProperty(txtIncome, i, , eCurrency)
   lblIncome.ForeColor = CONST_TEXT_BLUE
   
   Call SetCtrlProperty(cmdDetail, i)
   Call SetSmartTextBoxProperty(txtPerson, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtOperate, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtInvest, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtOtherExp, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtOtherInvest, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtTotal, i, True, eCurrency)
   Call SetSmartTextBoxProperty(txtRemark, i, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(grdData, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, , , gMaxLengthName)
   
   Call SetSmartTextBoxProperty(txtRatioPer, i, , eFloating, , , , CDbl(gConstFormat_percent))
   Call SetSmartTextBoxProperty(txtRatioOpr, i, , eFloating, , , , CDbl(gConstFormat_percent))
   
   Call SetCtrlProperty(cmdAddDetail, i)
   Call SetCtrlProperty(cmdEditDetail, i)
   Call SetCtrlProperty(cmdDeleteDetail, i)
   
   Call SetCtrlProperty(cmdSaveDetail, i)
   Call SetCtrlProperty(cmdCancelDetail, i)
   
   Call SetCtrlProperty(cmdPrintCal, i)
   Call SetCtrlProperty(cmdPrintReq, i)
   
   Call SetCtrlProperty(cmdDownload, i)
   Call SetCtrlProperty(cmdUpload, i)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   
   Call SetCtrlProperty(cmdImport, i)
   Call SetCtrlProperty(cmdExport, i)
   
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub


Private Function DownloadFile(path As String, fName As String, budgetYear As String, fType As Boolean) As Boolean
On Error GoTo ErrHandle
Dim useFileid As String

DownloadFile = False

If fType Then
   useFileid = sMsgFileId
Else
   useFileid = sFormFileId
End If
'   '******** get message file (if message file id exist and smartis host&port exist) *************
   If useFileid <> "" And CInt(useFileid) >= 0 Then
      Dim mSmtis As clsSmtis
      Set mSmtis = New clsSmtis
      
      
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Notice) Then
         If Not mSmtis.RecvFile(frmGhost.SmarTISc1, path, fName, useFileid) Then
                  If fType Then
                     Call MsgBox("ไม่พบไฟล์รายงานของปีงบประมาณ " & txtBudgetYear.text, vbInformation, MSG_TITLE_INFORMATION)
                  Else
                     Call MsgBox("ไม่พบไฟล์แบบฟอร์มรายงานประมาณการรายจ่าย", vbInformation, MSG_TITLE_INFORMATION)
                  End If
         Else
                  DownloadFile = True
         End If
         Call mSmtis.DisConnect(frmGhost.SmarTISc1)
      End If
      
   End If


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DownloadFile")
   Err.Raise gErrhandler.LastErrNo, "DownloadFile", gErrhandler.LastErrMsg
End Function

Private Function UploadFile(ByRef ErrMsg As String, fName As String, fType As Boolean) As Boolean
   Dim pSASD As Long
   Dim rcode As Long
   Dim filesize As Long
   Dim sFileId As Long
   Dim useFileid As String
      
   pSASD = gSaSc.SASDAlloc
      
   UploadFile = False
   
   If fType Then
      useFileid = sMsgFileId
   Else
      useFileid = sFormFileId
   End If
   
   If Not CheckHaveFileId(useFileid) Then
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "SEC_GetMsgFileId", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      useFileid = SASDGetValue(gSaSc, rcode, "FILE_ID")
   End If

   If CheckHaveFileId(useFileid) And fName <> "" Then
      Dim mSmtis As clsSmtis
      Set mSmtis = New clsSmtis
      sFileId = Val(useFileid)
      
      If Not mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Notice) Then GoTo BEFORE_EXIT
      If Not mSmtis.SendFile(frmGhost.SmarTISc1, fName, sFileId) Then GoTo BEFORE_EXIT
      
      useFileid = str(sFileId)
      Call mSmtis.DisConnect(frmGhost.SmarTISc1)
      
      'Call Service
      If fType Then
         sMsgFileId = useFileid
         If Not UpdateEstimate Then GoTo BEFORE_EXIT
      Else
         sFormFileId = useFileid
         If Not UpdateCommonFileId Then GoTo BEFORE_EXIT
      End If
      
      UploadFile = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_SaveAppMsg")
   Err.Raise gErrhandler.LastErrNo, "SEC_SaveAppMsg", gErrhandler.LastErrMsg
End Function

Private Function DeleteFile() As Boolean
On Error GoTo ErrHandle
   
   DeleteFile = False
   
   Dim mSmtis As clsSmtis
   Dim sFileId As Long
   
   If CheckHaveFileId(sMsgFileId) Then
      Set mSmtis = New clsSmtis
      sFileId = Val(sMsgFileId)
      
      If Not mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Notice) Then GoTo BEFORE_EXIT
      If Not mSmtis.RemoveFile(frmGhost.SmarTISc1, sFileId) Then GoTo BEFORE_EXIT
      Call mSmtis.DisConnect(frmGhost.SmarTISc1)
   
      DeleteFile = True
   Else
      DeleteFile = True
   End If

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteFile")
   Err.Raise gErrhandler.LastErrNo, "DeleteFile", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearField(Clear_All)
   
   txtBudgetYear.text = ""
   totalData = 1
   
   iMode = Add
   dMode = initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle

   txtOrgName.text = ""
   txtRatioOpr.text = ""
   txtRatioPer.text = ""

   dMode = Add
   Call SetDetailMode(dMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
Dim sEstimateC As Byte
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = edit Then
      iMode = Ready
      
      If Not LoadGetEstimate(sEstimateC) Then GoTo BEFORE_EXIT
      
   ElseIf iMode = Add Then
      Call ClearField(Clear_All)
      
      iMode = initial
      
      txtBudgetYear.text = ""
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
   End If
   
   dMode = initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   If sEstimateC > 0 Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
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

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then
      dMode = initial
   Else
      dMode = Ready
   End If
   
   Call SetDetailMode(dMode)
   
   grdData.row = grdData.RowCount
   
   txtOrgName.text = mCArray(grdData.row, COL.C_MAIN_ORG)
   txtRatioOpr.text = modUtil.Format_Number(mCArray(grdData.row, COL.C_RATIO_OPR), , False)
   txtRatioPer.text = modUtil.Format_Number(mCArray(grdData.row, COL.C_RATIO_PER), , False)
   grdData.Enabled = True
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If DeleteFile Then
      If DeleteEstimate Then
         iMode = initial
         dMode = initial
         Call SetMode(Me, iMode)
         Call SetLocalMode(dMode)
         Call ClearField
         txtBudgetYear.text = ""
      Else
         GoTo BEFORE_EXIT
      End If
   End If

   Call ClearField(Clear_All)
   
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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle

   If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียดการคำนวณต้นทุนผลผลิตและจัดทำประมาณการรายจ่าย"), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT

   If Not (grdData.row < 0) And Not (grdData.row > grdData.RowCount) Then
      mCArray.Remove (grdData.row)
   End If
   
   If mCArray.ItemCount = 0 Then
      txtOrgName.text = ""
      txtRatioOpr.text = ""
      txtRatioPer.text = ""
      dMode = initial
      Call SetDetailMode(dMode)
   End If

   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      If txtBudgetYear.text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtBudgetYear.Visible = True And txtBudgetYear.Enabled = True Then
            txtBudgetYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If Not CheckExpenseData(txtBudgetYear.text) Then
         Call GetResMsg(0, GetMsg(No_Data_Found, "รายการค่าใช้จ่ายประจำปี " & txtBudgetYear.text), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtBudgetYear.Visible = True And txtBudgetYear.Enabled = True Then
            txtBudgetYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   Dim frmDetail As frmACCS134_1

   Set frmDetail = New frmACCS134_1

   frmDetail.P_OwnerScrMode = iMode
   frmDetail.P_ESTIMATE_ID = mEstimateID
   frmDetail.P_BUDGET_YEAR = txtBudgetYear.text
   frmDetail.P_ESTIMATE_NO = txtEstimateNo.text
   frmDetail.P_YEARLY_FLAG = IIf(optYearly.value = True, "Y", "N")
   
   If Not iMode = Add And Not iMode = edit Then
      If Not LoadEstimateExp Then GoTo BEFORE_EXIT
   End If
   
   If Not mCArrDetail Is Nothing Then
      If mCArrDetail.ItemCount > 0 Then
         If Not frmDetail.Set_mCArray(mCArrDetail) Then GoTo BEFORE_EXIT
      End If
   End If

   frmDetail.Show vbModal
   If Not frmDetail.P_OK Then GoTo BEFORE_EXIT
   If Not frmDetail.Get_mCArray(mCArrDetail) Then GoTo BEFORE_EXIT
   
   txtPerson.text = Format_Number(frmDetail.P_SumP)
   txtOperate.text = Format_Number(frmDetail.P_SumO)
   txtInvest.text = Format_Number(frmDetail.P_SumI)
   txtOtherExp.text = Format_Number(frmDetail.P_SumE)
   txtOtherInvest.text = Format_Number(frmDetail.P_SumH)

BEFORE_EXIT:
   Set frmDetail = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frmDetail = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDownload_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS134d
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS134d
   frm.ImportOrExportFlag = True
   Load frm
   frm.Show vbModal
   
   If frm.isConFirm Then
      Dim pFileName As String
      Dim pPartName As String
      Dim bgYear As String
      
      pPartName = Mid$(frm.filename, 1, InStrRev(frm.filename, "\"))
      pFileName = Mid$(frm.filename, InStrRev(frm.filename, "\") + 1)
      
      bgYear = txtBudgetYear.text
      
      If pFileName = "" Then GoTo BEFORE_EXIT
      If Not DownloadFile(pPartName, pFileName, bgYear, True) Then GoTo BEFORE_EXIT
      Call MsgBox("Download รายงานเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION)
      mLock.UnlockUI
   End If

   Unload frm

   mLock.UnlockUI

 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDownload_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   dMode = Ready
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   If Not ChkDupGridData(mCArray, txtOrgName.text, grdData.row, COL.C_MAIN_ORG, lblOrg.Caption) Then
      GoTo BEFORE_EXIT
   End If

   dMode = edit
   tmpGridRow = grdData.row
   mCArray(grdData.row, COL.C_MAIN_ORG) = txtOrgName.text
   mCArray(grdData.row, COL.C_RATIO_PER) = modUtil.Format_Number(txtRatioPer.text, , False)
   mCArray(grdData.row, COL.C_RATIO_OPR) = modUtil.Format_Number(txtRatioOpr.text, , False)
   mCGridEX.Rebind
   grdData.row = tmpGridRow

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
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

Private Sub cmdExport_Click()
   On Error GoTo ErrHandle
   Dim frm As frmACCS134u
   Dim ErrMsg As String
   
   Dim mfsoFile As FileSystemObject
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS134u
   frm.ImportOrExportFlag = True
   Load frm
   frm.Show vbModal
   
   If frm.isConFirm Then
      Dim pFileName As String
      Dim pPartName As String
      Dim bgYear As String
      
'     pPartName = Trim$(frm.filename)
      pFileName = Trim$(frm.filename)
      
      If pFileName = "" Then GoTo BEFORE_EXIT
   
      Set mfsoFile = New FileSystemObject
      If Not mfsoFile.FileExists(pFileName) Then
         Call MsgBox("ไม่พบ File ที่จะส่ง" & vbNewLine & pFileName, vbCritical, MSG_TITLE_CRITICAL)
      Else
         If UploadFile(ErrMsg, pFileName, False) Then
            Call MsgBox("Upload แบบฟอร์มเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION)
            
            cmdImport.Enabled = cBoolTag(cmdImport.tag) And CheckHaveFileId(sFormFileId)
         Else
            Call MsgBox("ไม่สามารถ Upload แบบฟอร์มได้", vbCritical, MSG_TITLE_CRITICAL)
         End If
      End If
   End If

   Unload frm

   mLock.UnlockUI
 
BEFORE_EXIT:
   If Not mfsoFile Is Nothing Then Set mfsoFile = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS134d
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS134d
   frm.ImportOrExportFlag = True
   Load frm
   frm.Show vbModal

   If frm.isConFirm Then
      Dim pFileName As String
      Dim pPartName As String
      Dim bgYear As String

     pPartName = Mid$(frm.filename, 1, InStrRev(frm.filename, "\"))
     pFileName = Mid$(frm.filename, InStrRev(frm.filename, "\") + 1)

      bgYear = txtBudgetYear.text

      If pFileName = "" Then GoTo BEFORE_EXIT
      If Not DownloadFile(pPartName, pFileName, bgYear, False) Then GoTo BEFORE_EXIT
      Call MsgBox("Download แบบฟอร์มเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION)
      mLock.UnlockUI
   End If

   Unload frm

   mLock.UnlockUI
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdprintcal_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   Set rpt = New clsRptACCR114_121
   Call rpt.AddParam("ALL", "SERVICE")
   Call rpt.AddParam(txtBudgetYear.text, "BUDGET_YEAR")
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP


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
   Call gErrhandler.LogError(MODULE_NAME, "cmdprintcal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrintReq_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   Set rpt = New clsRptACCR122_124
   Call rpt.AddParam("ALL", "SERVICE")
   Call rpt.AddParam(txtBudgetYear.text, "BUDGET_YEAR")
   Call rpt.AddParam(Mid(GetServerUserDate, 4, 2), "BUDGET_MONTH")
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP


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
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sEstimateC As Byte
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertEstimate Then GoTo BEFORE_EXIT
      m_BUDGET_YEAR = Trim$(txtBudgetYear.text)
      If Not LoadGetEstimate(sEstimateC) Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not UpdateEstimate Then GoTo BEFORE_EXIT
      m_BUDGET_YEAR = Trim$(txtBudgetYear.text)
      If Not LoadGetEstimate(sEstimateC) Then GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   dMode = initial
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   If sEstimateC > 0 Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   End If
   txtBudgetYear.Enabled = True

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

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle

   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   If Not ChkDupGridData(mCArray, txtOrgName.text, grdData.ItemCount + 1, COL.C_MAIN_ORG, lblOrg.Caption) Then
      GoTo BEFORE_EXIT
   End If
   
   ReDim pData(COL.C_COUNT) As String
   If dMode = Add Then
      pData(COL.C_MAIN_ORG) = txtOrgName.text
      pData(COL.C_RATIO_PER) = modUtil.Format_Number(txtRatioPer.text, , False)
      pData(COL.C_RATIO_OPR) = modUtil.Format_Number(txtRatioOpr.text, , False)
      mCArray.Add pData
   End If
   
   mCGridEX.Rebind
   
   grdData.row = grdData.RowCount
   txtOrgName.text = ""
   txtRatioOpr.text = ""
   txtRatioPer.text = ""
   txtOrgName.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS134s
Dim sOrgCode As String
Dim sEstimateC As Byte
   If Not mLock.LockUI Then
      Exit Sub
   End If

Set frm = New frmACCS134s

   frm.Show vbModal

   If Not frm.SelectCancel Then
      m_BUDGET_YEAR = frm.P_BUDGET_YEAR
      mEstimateID = frm.P_ESTIMATE_ID
      If Not LoadGetEstimate(sEstimateC) Then GoTo BEFORE_EXIT
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetLocalMode(iMode)
      If sEstimateC > 0 Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      End If
   End If

BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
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

Private Sub cmdUpload_Click()
   On Error GoTo ErrHandle
   Dim frm As frmACCS134u
   Dim ErrMsg As String
   
   Dim mfsoFile As FileSystemObject
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS134u
   frm.ImportOrExportFlag = True
   Load frm
   frm.Show vbModal
   
   If frm.isConFirm Then
      Dim pFileName As String
      Dim pPartName As String
      Dim bgYear As String
      
'     pPartName = Trim$(frm.filename)
     pFileName = Trim$(frm.filename)
      
      If pFileName = "" Then GoTo BEFORE_EXIT
   
      Set mfsoFile = New FileSystemObject
      If Not mfsoFile.FileExists(pFileName) Then
         Call MsgBox("ไม่พบ File ที่จะส่ง" & vbNewLine & pFileName, vbCritical, MSG_TITLE_CRITICAL)
      Else
         If UploadFile(ErrMsg, pFileName, True) Then
            Call MsgBox("Upload รายงานเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION)
            
            cmdDownload.Enabled = cBoolTag(cmdDownload.tag) And CheckHaveFileId(sMsgFileId)
         Else
            Call MsgBox("ไม่สามารถ Upload รายงานได้", vbCritical, MSG_TITLE_CRITICAL)
         End If
      End If
   End If

   Unload frm

   mLock.UnlockUI
 
BEFORE_EXIT:
   If Not mfsoFile Is Nothing Then Set mfsoFile = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpload_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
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
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArrDetail = New CgrdArray
   
   Me.tag = SCREEN_ID
      
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdSave.tag = "SAVE"
   cmdPrintCal.tag = "PRINT_CAL"
   cmdPrintReq.tag = "PRINT_REQ"
   cmdDownload.tag = "DOWNLOAD_RPT"
   cmdUpload.tag = "UPLOAD_RPT"
   cmdImport.tag = "DOWNLOAD_FRM"
   cmdExport.tag = "UPLOAD_FRM"
   
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call initGrid
   
   Call GetCommonFileId
   
   iMode = initial
   dMode = initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

   SendKeys "{TAB}"
   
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Set mCArrDetail = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานหลัก", 11, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สัดส่วนงบบุคลากร", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สัดส่วนงบดำเนินงาน", 5, jgexAlignRight)
   
   m_TotalWidth = 22
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(COL.C_COUNT)
   Call mCArrDetail.Init(DCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function InsertEstimate() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

Dim sYearlyFlag As String
   
   InsertEstimate = False
   sYearlyFlag = IIf(optYearly.value = True, "Y", "N")

   pSASD = gSaSc.SASDAlloc
     
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_INCOME", UnFormat_Number(txtIncome.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_PER_EXP", UnFormat_Number(txtPerson.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_OPR_EXP", UnFormat_Number(txtOperate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_INV_EXP", UnFormat_Number(txtInvest.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_OTH_EXP", UnFormat_Number(txtOtherExp.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_OTH_INV_EXP", UnFormat_Number(txtOtherInvest.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", txtRemark.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", grdData.RowCount) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "YEARLY_FLAG", sYearlyFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_EXP_ROW_COUNT", mCArrDetail.ItemCount) Then GoTo BEFORE_EXIT
     
   For i = 0 To grdData.RowCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "NO", i + 1, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MAIN_ORG", mCArray(i + 1, COL.C_MAIN_ORG), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RATIO_PER", mCArray(i + 1, COL.C_RATIO_PER), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RATIO_OPR", mCArray(i + 1, COL.C_RATIO_OPR), i) Then GoTo BEFORE_EXIT
   Next i
   
   For i = 0 To mCArrDetail.ItemCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", mCArrDetail(i + 1, DCOL.C_EXP_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ESTIMATE_AMT", Unformat_Money(mCArrDetail(i + 1, DCOL.C_AMOUNT)), i) Then GoTo BEFORE_EXIT
   Next i
   
   If Not modUtil.CallService(gSaSc, "A1_InsEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mEstimateID = SASDGetValue(gSaSc, rcode, "ESTIMATE_ID")
   InsertEstimate = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertEstimate")
   Err.Raise gErrhandler.LastErrNo, "InsertEstimate", gErrhandler.LastErrMsg
End Function

Private Function UpdateEstimate() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

Dim sEstimateNo As String
Dim sYearlyFlag As String

   UpdateEstimate = False

   pSASD = gSaSc.SASDAlloc
   
   sEstimateNo = Trim$(txtEstimateNo.text)
   If sEstimateNo = "" Then sEstimateNo = "0"
   sYearlyFlag = IIf(optYearly.value = True, "Y", "N")
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_INCOME", UnFormat_Number(txtIncome.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_PER_EXP", UnFormat_Number(txtPerson.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_OPR_EXP", UnFormat_Number(txtOperate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_INV_EXP", UnFormat_Number(txtInvest.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_OTH_EXP", UnFormat_Number(txtOtherExp.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_OTH_INV_EXP", UnFormat_Number(txtOtherInvest.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FILE_ID", Val(sMsgFileId)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", txtRemark.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", grdData.RowCount) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_ID", mEstimateID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEARLY_FLAG", sYearlyFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_NO", sEstimateNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EST_EXP_ROW_COUNT", mCArrDetail.ItemCount) Then GoTo BEFORE_EXIT
      
   For i = 0 To grdData.RowCount - 1
         If Not SASDAddVar_Array(gSaSc, pSASD, "NO", i + 1, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "MAIN_ORG", mCArray(i + 1, COL.C_MAIN_ORG), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RATIO_PER", mCArray(i + 1, COL.C_RATIO_PER), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "RATIO_OPR", mCArray(i + 1, COL.C_RATIO_OPR), i) Then GoTo BEFORE_EXIT
   Next i
   
   For i = 0 To mCArrDetail.ItemCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", mCArrDetail(i + 1, DCOL.C_EXP_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ESTIMATE_AMT", Unformat_Money(mCArrDetail(i + 1, DCOL.C_AMOUNT)), i) Then GoTo BEFORE_EXIT
   Next
   
   If Not modUtil.CallService(gSaSc, "A1_UpdEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   UpdateEstimate = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateEstimate")
   Err.Raise gErrhandler.LastErrNo, "UpdateEstimate", gErrhandler.LastErrMsg
End Function

Private Function LoadEstimateExp() As Boolean
On Error GoTo ErrHandle

Dim lngSout As Long
Dim lngSin As Long

Dim pData() As String
Dim lngRowCount As Long
Dim lng_i As Long
Dim sServiceName As String

Dim cls As clsPipeData

Dim sBudgetYear As String
Dim sEstimateNo As String
Dim sYearlyFlag As String

   sServiceName = "A1_LstEstimateExp"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   sBudgetYear = Trim$(txtBudgetYear.text)
   sEstimateNo = Trim$(txtEstimateNo.text)
   sYearlyFlag = IIf(optYearly.value = True, "Y", "N")
   
   If m_BUDGET_YEAR <> "" And sEstimateNo <> "" And sYearlyFlag <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", m_BUDGET_YEAR) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "ESTIMATE_NO", sEstimateNo) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "YEARLY_FLAG", sYearlyFlag) Then GoTo BEFORE_EXIT
   ElseIf mEstimateID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "ESTIMATE_ID", mEstimateID) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , False) Then
      GoTo BEFORE_EXIT
   End If
      
   lngRowCount = Val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   mCArrDetail.Clear
   
   Set cls = New clsPipeData
   ReDim pData(DCOL.C_COUNT) As String
   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, DCOL.C_COUNT, lngSout) Then
         Set cls = Nothing
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(DCOL.C_BUDGET_TYPE_NAME, "BUDGET_TYPE_NAME")
      Call .SetValue(DCOL.C_EXP_NAME, "EXP_NAME")
      Call .SetValue(DCOL.C_AMOUNT, "ESTIMATE_AMT")
      
      Call .SetValue(DCOL.C_EXP_ID, "EXP_ID")
      Call .SetValue(DCOL.C_BUDGET_TYPE, "BUDGET_TYPE")
      
      For lng_i = 0 To lngRowCount - 1
         pData(DCOL.C_AMOUNT) = Format_Number(.GetValue(DCOL.C_AMOUNT))
         pData(DCOL.C_BUDGET_TYPE) = .GetValue(DCOL.C_BUDGET_TYPE)
         pData(DCOL.C_BUDGET_TYPE_NAME) = .GetValue(DCOL.C_BUDGET_TYPE_NAME)
         pData(DCOL.C_EXP_ID) = .GetValue(DCOL.C_EXP_ID)
         pData(DCOL.C_EXP_NAME) = .GetValue(DCOL.C_EXP_NAME)
         
         mCArrDetail.Add pData
      Next lng_i
      
   End With
   
   mCGridEX.Rebind
   
LoadEstimateExp = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadEstimateExp")
   Err.Raise gErrhandler.LastErrNo, "LoadEstimateExp", gErrhandler.LastErrMsg
End Function

Private Function LoadGetEstimate(ByRef sEstimateC As Byte) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

Dim sYearlyFlag As String
Dim sEstimateNo As String
Dim tmpEstId As String

   LoadGetEstimate = False
   mCArray.Clear
   mCGridEX.Rebind
   
   sYearlyFlag = IIf(optYearly.value = True, "Y", "N")
   sEstimateNo = Trim$(txtEstimateNo.text)
   If sEstimateNo = "" Then sEstimateNo = "0"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If mEstimateID = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", m_BUDGET_YEAR) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "YEARLY_FLAG", sYearlyFlag) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_NO", sEstimateNo) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_ID", mEstimateID) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "A1_GetEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
  
   RowCount = Val(SASDGetValue(gSaSc, rcode, row_count))
   
   mEstimateID = SASDGetValue(gSaSc, rcode, "ESTIMATE_ID")
   tmpEstId = mEstimateID
   txtBudgetYear.text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   sEstimateC = SASDGetValue(gSaSc, rcode, "CESTIMATE")
   sYearlyFlag = SASDGetValue(gSaSc, rcode, "YEARLY_FLAG")
   Select Case sYearlyFlag
      Case "Y"
         optYearly.value = True
         optMidYear.value = False
         txtEstimateNo.Enabled = False
         cmdPrintCal.Visible = True
         cmdPrintReq.Visible = True
      Case "N"
         optYearly.value = False
         optMidYear.value = True
         txtEstimateNo.Enabled = True
         cmdPrintCal.Visible = False
         cmdPrintReq.Visible = False
   End Select
   
   sEstimateNo = SASDGetValue(gSaSc, rcode, "ESTIMATE_NO")
   If sEstimateNo <> "0" Then
      txtEstimateNo.text = sEstimateNo
   Else
      txtEstimateNo.text = ""
   End If
   
   txtIncome.text = Format_Money(SASDGetValue(gSaSc, rcode, "EST_INCOME"), , , False, "0.00")
   txtInvest.text = Format_Money(SASDGetValue(gSaSc, rcode, "EST_INV_EXP"), , , False, "0.00")
   txtPerson.text = Format_Money(SASDGetValue(gSaSc, rcode, "EST_PER_EXP"), , , False, "0.00")
   txtOperate.text = Format_Money(SASDGetValue(gSaSc, rcode, "EST_OPR_EXP"), , , False, "0.00")
   txtOtherExp.text = Format_Money(SASDGetValue(gSaSc, rcode, "EST_OTH_EXP"), , , False, "0.00")
   txtOtherInvest.text = Format_Money(SASDGetValue(gSaSc, rcode, "EST_OTH_INV_EXP"), , , False, "0.00")
   txtRemark.text = SASDGetValue(gSaSc, rcode, "REMARK")
   txtTotal.text = Format_Money(Val(Unformat_Money(txtInvest.text)) + Val(Unformat_Money(txtPerson.text)) + Val(Unformat_Money(txtOperate.text)) + Val(Unformat_Money(txtOtherExp.text)) + Val(Unformat_Money(txtOtherInvest.text)), , , False, "0.00")
   txtCreateUser.text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtUpdateUser.text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   sMsgFileId = SASDGetValue(gSaSc, rcode, "FILE_ID")
   sFormFileId = SASDGetValue(gSaSc, rcode, "FORM_FILE_ID")
   
   
   If RowCount > 0 Then
      Set cls = New clsPipeData
      Call cls.Init(gSaSc, columnpipe, RowCount, COL.C_COUNT, rcode)
      
      'Not Available in DB anymore
      'Call cls.SetValue(COL.C_BUDGET_YEAR_DETAIL, "BUDGET_YEAR_DETAIL")
      Call cls.SetValue(COL.C_MAIN_ORG, "MAIN_ORG")
      Call cls.SetValue(COL.C_RATIO_PER, "RATIO_PER")
      Call cls.SetValue(COL.C_RATIO_OPR, "RATIO_OPR")
      
      mCArray.Clear
      
      ReDim pData(COL.C_COUNT) As String
      For i = 0 To RowCount - 1
         'pData(COL.C_BUDGET_YEAR_DETAIL) = cls.GetValue(COL.C_BUDGET_YEAR_DETAIL)
         pData(COL.C_MAIN_ORG) = cls.GetValue(COL.C_MAIN_ORG)
         pData(COL.C_RATIO_PER) = cls.GetValue(COL.C_RATIO_PER)
         pData(COL.C_RATIO_OPR) = cls.GetValue(COL.C_RATIO_OPR)
         
         mCArray.Add pData
      Next i
      
      mCGridEX.Rebind
   End If
   
   mEstimateID = tmpEstId
   
   Call LoadEstimateExp
   
   LoadGetEstimate = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetEstimate")
   Err.Raise gErrhandler.LastErrNo, "LoadGetEstimate", gErrhandler.LastErrMsg
End Function

Private Function DeleteEstimate() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

Dim sEstimateNo As String

   DeleteEstimate = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   sEstimateNo = Trim$(txtEstimateNo.text)
   If sEstimateNo = "" Then sEstimateNo = "0"
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_ID", mEstimateID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_NO", sEstimateNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", m_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A1_DelEstimate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   mCArray.Clear
   mCGridEX.Rebind
   
   DeleteEstimate = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteEstimate")
   Err.Raise gErrhandler.LastErrNo, "DeleteEstimate", gErrhandler.LastErrMsg
End Function

Private Function UpdateCommonFileId() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long

   UpdateCommonFileId = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FILE_ID", Val(sFormFileId)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_UpdEstimateFileId", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   UpdateCommonFileId = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateCommonFileId")
   Err.Raise gErrhandler.LastErrNo, "UpdateEstimate", gErrhandler.LastErrMsg
End Function

Private Function GetCommonFileId() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim RowCount As Long
   Dim i As Long

   GetCommonFileId = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "COMMON_NAME", "P2ACC1_ESTIMATE_ORIGINAL_FILE_ID", 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", 1) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "EMS_LstCommonProperty", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = Val(sData)
   For i = 0 To RowCount - 1
      sData = SASDGetValue_Array(gSaSc, rcode, "COMMON_NAME", i)
      If Trim$(sData) = "P2ACC1_ESTIMATE_ORIGINAL_FILE_ID" Then
         sFormFileId = SASDGetValue_Array(gSaSc, rcode, "COMMON_VALUE", i)
      End If
   Next i
   
   GetCommonFileId = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetCommonFileId")
   Err.Raise gErrhandler.LastErrNo, "GetCommonFileId", gErrhandler.LastErrMsg
End Function

Private Sub SummaryAmount()
On Error GoTo ErrHandle

   txtTotal.text = Format_Number(Val(Unformat_Money(txtInvest.text)) + Val(Unformat_Money(txtPerson.text)) + Val(Unformat_Money(txtOperate.text)) + Val(Unformat_Money(txtOtherExp.text)) + Val(Unformat_Money(txtOtherInvest.text)))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SummaryAmount")
   Err.Raise gErrhandler.LastErrNo, "SummaryAmount", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS134 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetLocalMode(ByVal ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
         txtBudgetYear.Enabled = True
         txtIncome.Enabled = False
         txtRemark.Enabled = False
         
         txtPerson.Enabled = False
         txtOperate.Enabled = False
         txtInvest.Enabled = False
         txtOtherExp.Enabled = False
         txtOtherInvest.Enabled = False
         
         optMidYear.Enabled = True
         optYearly.Enabled = True
         
         cmdDetail.Enabled = False
         
         grdData.Enabled = False
         cmdPrintCal.Enabled = False
         cmdPrintReq.Enabled = False
         cmdPrintCal.Visible = False
         cmdPrintReq.Visible = False
         cmdDownload.Visible = False
         cmdUpload.Visible = False
         
         cmdImport.Visible = True
         cmdExport.Visible = True
         cmdImport.Enabled = cBoolTag(cmdImport.tag) And CheckHaveFileId(sFormFileId)
         cmdExport.Enabled = cBoolTag(cmdExport.tag)
         
      Case Ready
         txtBudgetYear.Enabled = True
         txtIncome.Enabled = False
         txtRemark.Enabled = False
         
'         txtPerson.Enabled = False
'         txtOperate.Enabled = False
'         txtInvest.Enabled = False
         
         cmdDetail.Enabled = True
         
         optMidYear.Enabled = True
         optYearly.Enabled = True
         
         grdData.Enabled = True
         cmdPrintCal.Enabled = cBoolTag(cmdPrintCal.tag)
         cmdPrintReq.Enabled = cBoolTag(cmdPrintReq.tag)
         cmdDownload.Visible = True
         cmdUpload.Visible = True
               
         cmdDownload.Enabled = cBoolTag(cmdDownload.tag) And CheckHaveFileId(sMsgFileId)
         cmdUpload.Enabled = cBoolTag(cmdUpload.tag)
         
         cmdImport.Visible = True
         cmdExport.Visible = True
         cmdImport.Enabled = cBoolTag(cmdImport.tag) And CheckHaveFileId(sFormFileId)
         cmdExport.Enabled = cBoolTag(cmdExport.tag)
         
         mLock.UnlockUI
         If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
            txtBudgetYear.SetFocus
         End If

      Case Add
         txtBudgetYear.Enabled = True
         txtIncome.Enabled = True
         txtRemark.Enabled = True
         
'         txtPerson.Enabled = True
'         txtOperate.Enabled = True
'         txtInvest.Enabled = True
         
         cmdDetail.Enabled = True
         
         optMidYear.Enabled = True
         optYearly.Enabled = True
         
         grdData.Enabled = True
         cmdPrintCal.Enabled = False
         cmdPrintReq.Enabled = False
         cmdPrintCal.Visible = False
         cmdPrintReq.Visible = False
         cmdDownload.Visible = False
         cmdUpload.Visible = False
         cmdImport.Visible = False
         cmdExport.Visible = False
         
         mLock.UnlockUI
         If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
            txtBudgetYear.SetFocus
         End If
         
      Case edit
         txtBudgetYear.Enabled = False
         txtIncome.Enabled = True
         txtRemark.Enabled = True
         
'         txtPerson.Enabled = True
'         txtOperate.Enabled = True
'         txtInvest.Enabled = True
         
         cmdDetail.Enabled = True
         
         optMidYear.Enabled = False
         optYearly.Enabled = False
         
         grdData.Enabled = True
         cmdPrintCal.Enabled = False
         cmdPrintReq.Enabled = False
         cmdPrintCal.Visible = False
         cmdPrintReq.Visible = False
         cmdDownload.Visible = False
         cmdUpload.Visible = False
         cmdImport.Visible = False
         cmdExport.Visible = False
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
         txtOrgName.Locked = True
         txtRatioPer.Locked = True
         txtRatioOpr.Locked = True
         
         grdData.Enabled = True
         
         If iMode = initial Or iMode = Ready Then
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
            cmdEditDetail.Visible = True: cmdEditDetail.Enabled = False
            cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = False
         Else
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = True
            cmdEditDetail.Visible = True: cmdEditDetail.Enabled = False
            cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = False
         End If
      
         cmdSaveDetail.Visible = False: cmdSaveDetail.Enabled = False
         cmdCancelDetail.Visible = False: cmdCancelDetail.Enabled = False
         
      Case Ready
         txtOrgName.Locked = False
         txtRatioPer.Locked = False
         txtRatioOpr.Locked = False
         
         grdData.Enabled = True
         
         cmdAddDetail.Visible = True: cmdAddDetail.Enabled = True
         
         cmdEditDetail.Visible = True: cmdEditDetail.Enabled = True
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = True
         
         cmdSaveDetail.Visible = False: cmdSaveDetail.Enabled = False
         cmdCancelDetail.Visible = False: cmdCancelDetail.Enabled = False
         
      Case Add
         txtOrgName.Locked = False
         txtRatioPer.Locked = False
         txtRatioOpr.Locked = False
         
         grdData.Enabled = False
         
         cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
         
         cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = True: cmdSaveDetail.Enabled = True
         cmdCancelDetail.Visible = True: cmdCancelDetail.Enabled = True
         
         If txtOrgName.Visible And txtOrgName.Enabled Then
            txtOrgName.SetFocus
         End If
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   txtOrgName.text = mCArray(grdData.row, COL.C_MAIN_ORG)
   txtRatioOpr.text = modUtil.Format_Number(mCArray(grdData.row, COL.C_RATIO_OPR), , False)
   txtRatioPer.text = modUtil.Format_Number(mCArray(grdData.row, COL.C_RATIO_PER), , False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField(Optional ClearSceenLevel As enum_ClearScr_Level)
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox _
         And obj.name <> "txtBudgetYear" _
         And obj.name <> "txtEstimateNo" Then
         obj.text = ""
      End If
   Next
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
      
   If ClearSceenLevel >= Clear_After_Estimate_No Then
      mCArrDetail.Clear
   End If
   
   If ClearSceenLevel >= Clear_After_Option Then
      txtEstimateNo.text = ""
   End If
   
   If ClearSceenLevel >= Clear_After_BudgetYear Then
      optYearly.value = True
      optMidYear.value = False
      txtEstimateNo.Enabled = False
   End If
   
   If ClearSceenLevel >= Clear_All Then
      txtBudgetYear.text = ""
   End If
   
   mEstimateID = ""
            
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableField(pData As Boolean)
On Error GoTo ErrHandle

   txtIncome.Enabled = pData
   txtInvest.Enabled = pData
   txtOperate.Enabled = pData
   txtPerson.Enabled = pData
   txtOtherExp.Enabled = pData
   txtOtherInvest.Enabled = pData
   txtRemark.Enabled = pData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableField")
   Err.Raise gErrhandler.LastErrNo, "SetEnableField", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableDetail(pData As Boolean)
On Error GoTo ErrHandle

   txtOrgName.Locked = Not pData
   txtRatioOpr.Locked = Not pData
   txtRatioPer.Locked = Not pData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableDetail")
   Err.Raise gErrhandler.LastErrNo, "SetEnableDetail", gErrhandler.LastErrMsg
End Sub



Private Sub optMidYear_Click()
On Error GoTo ErrHandle
   lblIncome.ForeColor = CONST_TEXT_BLACK
   lblEstimateNo.ForeColor = CONST_TEXT_BLUE
'   lblOrg.ForeColor = CONST_TEXT_BLACK
'   lblRatio.ForeColor = CONST_TEXT_BLACK
'   lblRatioOpr.ForeColor = CONST_TEXT_BLACK
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
         
   If iMode = initial Or iMode = Ready Then
      txtEstimateNo.Enabled = True
      
      Call ClearField(Clear_After_Option)
      iMode = initial
      dMode = initial
      Call SetMode(Me, iMode)
      Call SetLocalMode(dMode)
      Call SetEnableField(False)
      Call SetEnableDetail(False)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optMidYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optYearly_Click()
On Error GoTo ErrHandle
   lblIncome.ForeColor = CONST_TEXT_BLUE
   lblEstimateNo.ForeColor = CONST_TEXT_BLACK
'   lblOrg.ForeColor = CONST_TEXT_BLUE
'   lblRatio.ForeColor = CONST_TEXT_BLUE
'   lblRatioOpr.ForeColor = CONST_TEXT_BLUE
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtEstimateNo.Enabled = False
   
   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   
   Call ClearField(Clear_After_Option)
   iMode = initial
   dMode = initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(dMode)
   Call SetEnableField(False)
   Call SetEnableDetail(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optYearly_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   If iMode = Add Then GoTo BEFORE_EXIT
   
   Call ClearField(Clear_After_BudgetYear)
   iMode = initial
   dMode = initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(dMode)
   Call SetEnableField(False)
   Call SetEnableDetail(False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim sEstimateC As Byte
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not ValidateCondition Then GoTo BEFORE_EXIT

   m_BUDGET_YEAR = Trim$(txtBudgetYear.text)
   
   If Not LoadGetEstimate(sEstimateC) Then
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   If sEstimateC > 0 Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEstimateNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then GoTo BEFORE_EXIT
   
   Call ClearField(Clear_After_Estimate_No)
   iMode = initial
   dMode = initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(dMode)
   Call SetEnableField(False)
   Call SetEnableDetail(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimateNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle

   If txtBudgetYear.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.Visible = True And txtBudgetYear.Enabled = True Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optMidYear.value = True And txtEstimateNo.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEstimateNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEstimateNo.Visible = True And txtEstimateNo.Enabled = True Then
         txtEstimateNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateCondition = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Sub txtEstimateNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim sEstimateC As Byte
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not ValidateCondition Then GoTo BEFORE_EXIT
   
   m_BUDGET_YEAR = Trim$(txtBudgetYear.text)
   
   If Not LoadGetEstimate(sEstimateC) Then
      mLock.UnlockUI
      If txtEstimateNo.Visible And txtEstimateNo.Enabled Then
         txtEstimateNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   If sEstimateC > 0 Then
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEstimateNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInvest_Change()
On Error GoTo ErrHandle

   Call SummaryAmount

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInvest_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOtherInvest_Change()
On Error GoTo ErrHandle

   Call SummaryAmount

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOtherInvest_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOperate_Change()
On Error GoTo ErrHandle

   Call SummaryAmount

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOperate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPerson_Change()
On Error GoTo ErrHandle

   Call SummaryAmount

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPerson_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOtherExp_Change()
On Error GoTo ErrHandle
   Call SummaryAmount
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOtherExp_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim ratioOpr As Long
Dim ratioPer As Long
ValidateData = False

   If iMode = Add Then
      If txtBudgetYear.text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtBudgetYear.Visible = True And txtBudgetYear.Enabled = True Then
            txtBudgetYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtIncome.text = "" And optYearly.value Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblIncome.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtIncome.Visible = True And txtIncome.Enabled = True Then
         txtIncome.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArrDetail.ItemCount > 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายการคำนวณต้นทุนผลผลิตและจัดทำประมาณการรายจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdDetail.Visible = True And cmdDetail.Enabled = True Then
         cmdDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optYearly.value = True Then
      If grdData.RowCount = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "รายการคำนวณต้นทุนผลผลิตและจัดทำประมาณการรายจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   ratioOpr = 0
   ratioPer = 0
   For i = 1 To grdData.RowCount
      ratioOpr = ratioOpr + Val(mCArray(i, COL.C_RATIO_OPR))
      ratioPer = ratioPer + Val(mCArray(i, COL.C_RATIO_PER))
   Next i
   
   If ratioPer <> 100 And grdData.ItemCount > 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRatio.Caption, vbNewLine & "สัดส่วน(รวม)ต้องเท่ากับ 100"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If ratioOpr <> 100 And grdData.ItemCount > 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRatioOpr.Caption, vbNewLine & "สัดส่วน(รวม)ต้องเท่ากับ 100"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
'   If mCArrDetail.ItemCount = 0 Then
'      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดข้อมูลประมาณการรายจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If cmdDetail.Visible = True And cmdDetail.Enabled = True Then
'         cmdDetail.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
Dim i As Long
   ValidateDetail = False
   
   If txtOrgName.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOrgName.Enabled And txtOrgName.Visible Then txtOrgName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtRatioPer.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRatio.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRatioPer.Enabled And txtRatioPer.Visible Then txtRatioPer.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtRatioOpr.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRatioOpr.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRatioOpr.Enabled And txtRatioOpr.Visible Then txtRatioOpr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtRatioOpr.text = "" And txtRatioPer.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, vbNewLine & lblRatio.Caption & "หรือ" & lblRatioOpr.Caption & "ต้องไม่เท่ากับศูนย์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRatioPer.Enabled And txtRatioPer.Visible Then txtRatioPer.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   
   ValidateDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function CheckHaveFileId(ByVal pFileId As String) As Boolean
On Error GoTo ErrHandle

   CheckHaveFileId = False
   If pFileId <> "" Then
      If CInt(pFileId) >= 0 Then
         CheckHaveFileId = True
      End If
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckHaveFileId")
   Err.Raise gErrhandler.LastErrNo, "CheckHaveFileId", gErrhandler.LastErrMsg
End Function

Private Function CheckExpenseData(pBudgetYear As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_LstExpense", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
    
   RowCount = Val(SASDGetValue(gSaSc, rcode, row_count))
      
  If RowCount > 0 Then
      CheckExpenseData = True
   Else
      CheckExpenseData = False
   End If
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CheckExpenseData")
   Err.Raise gErrhandler.LastErrNo, "CheckExpenseData", gErrhandler.LastErrMsg
End Function
