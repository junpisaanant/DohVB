VERSION 5.00
Begin VB.Form frmACCS415 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8550
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12825
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8550
   ScaleWidth      =   12825
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.SmartTextBox txtModel_name 
      Height          =   315
      Left            =   2640
      TabIndex        =   47
      TabStop         =   0   'False
      Top             =   3090
      Width           =   8475
      _ExtentX        =   14949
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
   Begin EMS.SmartTextBox txtMake_name 
      Height          =   315
      Left            =   2640
      TabIndex        =   46
      TabStop         =   0   'False
      Top             =   2730
      Width           =   8475
      _ExtentX        =   14949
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
   Begin EMS.SmartTextBox txtCap_name 
      Height          =   315
      Left            =   2640
      TabIndex        =   45
      TabStop         =   0   'False
      Top             =   2370
      Width           =   8475
      _ExtentX        =   14949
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
   Begin EMS.SmartTextBox txtQuantity 
      Height          =   315
      Left            =   1860
      TabIndex        =   43
      TabStop         =   0   'False
      Top             =   3450
      Width           =   735
      _ExtentX        =   1296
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
   Begin EMS.SmartTextBox txtModel_id 
      Height          =   315
      Left            =   1860
      TabIndex        =   42
      TabStop         =   0   'False
      Top             =   3090
      Width           =   735
      _ExtentX        =   1296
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
   Begin EMS.SmartTextBox txtCap_id 
      Height          =   315
      Left            =   1860
      TabIndex        =   40
      TabStop         =   0   'False
      Top             =   2370
      Width           =   735
      _ExtentX        =   1296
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
   Begin EMS.SmartTextBox txtMake_id 
      Height          =   315
      Left            =   1860
      TabIndex        =   41
      TabStop         =   0   'False
      Top             =   2730
      Width           =   735
      _ExtentX        =   1296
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
   Begin EMS.SmartTextBox txtHeadReason 
      Height          =   315
      Left            =   2130
      TabIndex        =   38
      TabStop         =   0   'False
      Top             =   1125
      Width           =   8040
      _ExtentX        =   14182
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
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
   Begin EMS.SmartTextBox txtHeadEQ_Con_No 
      Height          =   315
      Left            =   2130
      TabIndex        =   37
      TabStop         =   0   'False
      Top             =   750
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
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
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ยืนยันปรับปรุง"
      Height          =   375
      Left            =   3660
      TabIndex        =   30
      Top             =   6735
      Width           =   1815
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   0
      TabIndex        =   29
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdnotApprove 
      Caption         =   "ไม่อนุมัติให้ปรับปรุง"
      Height          =   375
      Left            =   5550
      TabIndex        =   28
      Top             =   6735
      Width           =   1815
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   27
      Top             =   6735
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   1
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเอกสาร"
         Height          =   1455
         Left            =   90
         TabIndex        =   21
         Top             =   150
         Width           =   11535
         Begin EMS.SmartTextBox txtEq_con_date 
            Height          =   315
            Left            =   5910
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   690
            Width           =   1005
            _ExtentX        =   1773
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
         Begin EMS.SmartTextBox txtDoc_date 
            Height          =   315
            Left            =   5910
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   300
            Width           =   1005
            _ExtentX        =   1773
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
         Begin VB.CommandButton cmdSearchHeader 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   3720
            TabIndex        =   35
            Top             =   300
            Width           =   375
         End
         Begin EMS.SmartTextBox txtHeadDoc_no 
            Height          =   315
            Left            =   2040
            TabIndex        =   36
            Top             =   300
            Width           =   1650
            _ExtentX        =   2910
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ : "
            ForeColor       =   &H000000FF&
            Height          =   285
            Left            =   8580
            TabIndex        =   71
            Top             =   330
            Width           =   2865
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สาเหตุที่ปรับปรุง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   720
            TabIndex        =   26
            Top             =   1080
            Width           =   1245
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   4845
            TabIndex        =   25
            Top             =   345
            Width           =   960
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สัญญา"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   4275
            TabIndex        =   24
            Top             =   690
            Width           =   1530
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงสัญญาเลขที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   735
            TabIndex        =   23
            Top             =   720
            Width           =   1230
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสาร"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   1035
            TabIndex        =   22
            Top             =   345
            Width           =   930
         End
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ข้อมูลหลังการปรับปรุง"
         Height          =   1110
         Left            =   90
         TabIndex        =   53
         Top             =   5160
         Width           =   11535
         Begin EMS.SmartTextBox txtDeValueACCR_O 
            Height          =   315
            Left            =   2130
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   620
            Width           =   1410
            _ExtentX        =   2487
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
         Begin EMS.SmartTextBox txtPostAccDiff 
            Height          =   315
            Left            =   3840
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   260
            Width           =   1410
            _ExtentX        =   2487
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
         Begin EMS.SmartTextBox txtAssetNetValue_O 
            Height          =   315
            Left            =   7650
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   620
            Width           =   1410
            _ExtentX        =   2487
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
         Begin EMS.SmartTextBox txtDeprecValue_O 
            Height          =   315
            Left            =   7650
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   260
            Width           =   1410
            _ExtentX        =   2487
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
         Begin EMS.SmartTextBox txtAssetNetValue_N 
            Height          =   315
            Left            =   9360
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   620
            Width           =   1410
            _ExtentX        =   2487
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
         Begin EMS.SmartTextBox txtDeprecValue_N 
            Height          =   315
            Left            =   9360
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   260
            Width           =   1410
            _ExtentX        =   2487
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
         Begin EMS.SmartTextBox txtDeValueACCR_N 
            Height          =   315
            Left            =   3840
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   620
            Width           =   1410
            _ExtentX        =   2487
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
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเสื่อมสะสม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1125
            TabIndex        =   67
            Top             =   680
            Width           =   900
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ส่วนต่างค่าเสื่อมราคาสินทรัพย์ที่ลงบัญชีแล้ว"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   780
            TabIndex        =   66
            Top             =   320
            Width           =   2985
         End
         Begin VB.Label lblDepValue 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเสื่อมราคาสินทรัพย์รายเดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   5430
            TabIndex        =   65
            Top             =   320
            Width           =   2175
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "มูลค่าสุทธิ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6945
            TabIndex        =   64
            Top             =   680
            Width           =   660
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9120
            TabIndex        =   63
            Top             =   680
            Width           =   195
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3600
            TabIndex        =   62
            Top             =   680
            Width           =   195
         End
         Begin VB.Label lblDepValue 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   9120
            TabIndex        =   61
            Top             =   320
            Width           =   195
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดเครื่องจักรกล"
         Height          =   2640
         Left            =   90
         TabIndex        =   2
         Top             =   1590
         Width           =   11535
         Begin EMS.SmartTextBox txtEng_name 
            Height          =   315
            Left            =   2550
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   510
            Width           =   8475
            _ExtentX        =   14949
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
         Begin EMS.SmartTextBox txtEng_id 
            Height          =   315
            Left            =   1770
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   510
            Width           =   735
            _ExtentX        =   1296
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
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "คัน/เครื่อง"
            Height          =   195
            Left            =   2580
            TabIndex        =   8
            Top             =   1995
            Width           =   735
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "จำนวน"
            Height          =   195
            Left            =   1185
            TabIndex        =   7
            Top             =   1950
            Width           =   495
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   8
            Left            =   420
            TabIndex        =   6
            Top             =   510
            Width           =   1275
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ยี่ห้อเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   420
            TabIndex        =   5
            Top             =   1230
            Width           =   1275
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "รุ่นเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   420
            TabIndex        =   4
            Top             =   1590
            Width           =   1275
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสสมรรถนะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   3
            Top             =   870
            Width           =   1275
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00E8EFE0&
         Height          =   990
         Left            =   90
         TabIndex        =   9
         Top             =   4170
         Width           =   11535
         Begin EMS.SmartTextBox txtRecieveDate_N 
            Height          =   315
            Left            =   3090
            TabIndex        =   70
            TabStop         =   0   'False
            Top             =   390
            Width           =   1035
            _ExtentX        =   1826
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
         Begin EMS.SmartTextBox txtRecieveDate 
            Height          =   315
            Left            =   1800
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   390
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtUsefulLife 
            Height          =   315
            Left            =   6060
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   390
            Width           =   495
            _ExtentX        =   873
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
         Begin EMS.SmartTextBox txtUsefulLife_N 
            Height          =   315
            Left            =   6930
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   390
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtUnitPrice 
            Height          =   315
            Left            =   8640
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   390
            Width           =   1080
            _ExtentX        =   1905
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
         Begin EMS.SmartTextBox txtUnitPrice_N 
            Height          =   315
            Left            =   10200
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   390
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxLength       =   16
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
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   9900
            TabIndex        =   15
            Top             =   450
            Width           =   195
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "อายุการใช้งาน(ปี)"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   4680
            TabIndex        =   14
            Top             =   420
            Width           =   1215
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   6690
            TabIndex        =   13
            Top             =   420
            Width           =   195
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "=>"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   2850
            TabIndex        =   12
            Top             =   420
            Width           =   195
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่ตรวจรับ"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   780
            TabIndex        =   11
            Top             =   420
            Width           =   945
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "ราคาต่อหน่วย"
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   7590
            TabIndex        =   10
            Top             =   420
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   120
         TabIndex        =   16
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   3300
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   120
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   6240
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   9300
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   120
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   20
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   19
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   18
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   17
            Top             =   180
            Width           =   555
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   0
      Top             =   6735
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS415"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS415"
Private Const SCREEN_ID = "ACCS415"
Private Const TITLE_NAME = "ยืนยันปรับปรุงสินทรัพย์ กลุ่มเครื่องจักรกล"

Private Const CALEN_REG_DOC = 0
Private Const CALEN_DOC_NO = 1
Private Const CALEN_RECIEVE = 2

Private Enum col
   C_ADJ_EQ_CON_ID
   C_DOC_NO
   C_DOC_DATE
   C_EQ_CON_NO
   C_EQ_CON_DATE
   C_RECEIPT_ORDER
   C_REMARK
   C_EQ_TYPE_CODE
   C_EQ_TYPE_NAME
   C_EQ_CAP_CODE
   C_EQ_CAP_NAME
   C_EQ_MAKE_CODE
   C_EQ_MAKE_NAME
   C_EQ_MODEL_CODE
   C_EQ_MODEL_NAME
   C_QUANTITY
   C_RECEIPT_DATE_FROM
   C_RECEIPT_DATE_TO
   C_ECO_LIFE_DOH_FROM
   C_ECO_LIFE_DOH_TO
   C_COST_FROM
   C_COST_TO
   C_DOC_STATUS
   C_ADJ_YYYYMM
   C_COUNT
End Enum

Private pData() As String

Private mAdjBuildDocID As String

Private mRegDocID As String
Private mRegDocType As String

Private mDocStatus As String
Private mBuildID As String
Private mBuildNo As String
Private mBuildName As String
Private mUsefullife As String
Private mPrice As String
Private mUnitID As String
Private mReceiveDate As String
Private mUnitShortName As String
Private lngTmpRow As Long

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode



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

Private Sub cmdnotApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
'===============================================================
   If MsgBox(GetMsg(Confirmation, "ไม่อนุมัติให้ปรับปรุงสินทรัพย์"), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
'===============================================================
   If Not NoApproveDoc Then GoTo BEFORE_EXIT
'===============================================================
   If Not LoadEqdata Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet
'===============================================================
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdnotApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS415s
   If Not mLock.lockUI Then
      Exit Sub
   End If

Set frm = New frmACCS415s

   frm.show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtHeadDoc_no.Text = frm.P_DOC_NO
   If Not LoadEqdata Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet

BEFORE_EXIT:
   Unload frm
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

Private Sub cmdSearchHeader_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS415s
   If Not mLock.lockUI Then
      Exit Sub
   End If

Set frm = New frmACCS415s

   frm.show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtHeadDoc_no.Text = frm.P_DOC_NO
   If Not LoadEqdata Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchHeader_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
'===============================================================
   If MsgBox(GetMsg(Confirmation, "" & TITLE_NAME), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
'===============================================================
   If Not ApproveDoc Then GoTo BEFORE_EXIT
'===============================================================
   If Not LoadEqdata Then GoTo BEFORE_EXIT
   Call SetButtonAfterGet
'===============================================================
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   ReDim pData(col.C_COUNT)
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If


   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"
   cmdSearchHeader.tag = "SEARCH"
   cmdApprove.tag = "APPROVE"
   cmdnotApprove.tag = "REJECT"

   Call LoadInterface
   Call SetTabIndex
   lblDepValue(0).Visible = False
   lblDepValue(1).Visible = False
   txtDeprecValue_O.Visible = False
   txtDeprecValue_N.Visible = False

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

Private Sub LoadInterface()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True)
   iMode = Initial
   Call SetMode(Me, iMode)
   
'=================================================
   txtHeadEQ_Con_No.Locked = True

   
   cmdApprove.Enabled = False
   cmdnotApprove.Enabled = False
'=================================================
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "LoadInterface")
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmACCS415 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function ApproveDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
ApproveDoc = False

   sServiceName = "E1_ConFAdjEquipCon"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_EQ_CON_ID", txtHeadEQ_Con_No.tag) Then GoTo BEFORE_EXIT
   'If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

ApproveDoc = True
BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveDoc")
   Err.Raise gErrhandler.LastErrNo, "ApproveDoc", gErrhandler.LastErrMsg
End Function

Private Function NoApproveDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
NoApproveDoc = False

   sServiceName = "A4_CancelAdjEquipCon"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ADJ_EQ_CON_ID", txtHeadEQ_Con_No.tag) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

NoApproveDoc = True
BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "NoApproveDoc")
   Err.Raise gErrhandler.LastErrNo, "ApproveDoc", gErrhandler.LastErrMsg
End Function

Private Sub txtHeadDoc_no_Change()
On Error GoTo ErrHandle
   
   Call ClearAll
   txtHeadEQ_Con_No.Text = ""
   txtEq_con_date.Text = ""
   txtDoc_date.Text = ""
   txtHeadReason.Text = ""
   iMode = Initial
   cmdApprove.Enabled = False
   cmdnotApprove.Enabled = False
   lblStatus.Caption = "สถานะ : "
   Call SetMode(Me, iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtHeadDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtHeadDoc_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Len(Trim$(txtHeadDoc_no.Text)) = 0 Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่เอกสาร", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
   End If
   
   If Not LoadEqdata Then
      txtHeadDoc_no.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   Call SetButtonAfterGet
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtHeadDoc_no_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function validateData() As Boolean
On Error GoTo ErrHandle
   validateData = False

      If Len(txtHeadDoc_no.Text) <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่เอกสาร"), , vbExclamation)
         GoTo BEFORE_EXIT
      End If



   validateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Sub SetButtonAfterGet()
On Error GoTo ErrHandle
iMode = Ready
   Call SetMode(Me, iMode)
   cmdApprove.Enabled = cBoolTag(cmdApprove.tag)
   cmdnotApprove.Enabled = cBoolTag(cmdApprove.tag)
   If mDocStatus <> A4_DOC_STATUS_S Then
      cmdApprove.Enabled = False
      cmdnotApprove.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonAfterGet")
   Err.Raise gErrhandler.LastErrNo, "SetButtonAfterGet", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   txtHeadDoc_no.tabIndex = Index
   Index = Index + 1
   cmdSearchHeader.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdApprove.tabIndex = Index
   Index = Index + 1
   cmdnotApprove.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   Index = Index + 1


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function LoadEqdata() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim rowCount As Long
Dim i As Long
Dim cls As clsPipeData
Dim stmp As String
LoadEqdata = False
   Set cls = New clsPipeData
   
   sServiceName = "A4_GetAdjEquipCon"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(txtHeadDoc_no.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", "F") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   '=================================================
   '=== Header ===
   txtHeadEQ_Con_No.tag = SASDGetValue(gSaSc, rcode, "ADJ_EQ_CON_ID")
   txtHeadEQ_Con_No.Text = SASDGetValue(gSaSc, rcode, "EQ_CON_NO")
   txtDoc_date.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   txtEq_con_date.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "EQ_CON_DATE"))
   txtHeadReason.Text = SASDGetValue(gSaSc, rcode, "REMARK")
   '=================================================
   '=== Detail ===
   txtEng_id.Text = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
   txtEng_name.Text = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   txtCap_id.Text = SASDGetValue(gSaSc, rcode, "EQ_CAP_CODE")
   txtCap_name.Text = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
   txtMake_id.Text = SASDGetValue(gSaSc, rcode, "EQ_MAKE_CODE")
   txtMake_name.Text = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME")
   txtModel_id.Text = SASDGetValue(gSaSc, rcode, "EQ_MODEL_CODE")
   txtModel_name.Text = SASDGetValue(gSaSc, rcode, "EQ_MODEL_NAME")
   txtQuantity.Text = SASDGetValue(gSaSc, rcode, "QUANTITY")
   '==================================================
   txtRecieveDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "RECEIPT_DATE_FROM"))
   stmp = SASDGetValue(gSaSc, rcode, "RECEIPT_DATE_TO")
   If stmp <> "" Then txtRecieveDate_N.Text = ThaiDate(stmp)
   txtUsefulLife.Text = SASDGetValue(gSaSc, rcode, "ECO_LIFE_DOH_FROM")
   stmp = SASDGetValue(gSaSc, rcode, "ECO_LIFE_DOH_TO")
   If stmp <> "" Then txtUsefulLife_N.Text = stmp
   txtUnitPrice.Text = Format_Number(SASDGetValue(gSaSc, rcode, "COST_FROM"))
   stmp = SASDGetValue(gSaSc, rcode, "COST_TO")
   If stmp <> "" Then txtUnitPrice_N.Text = Format_Number(stmp)
    '==================================================
    stmp = SASDGetValue(gSaSc, rcode, "POST_ACC_DIFF")
   If stmp <> "" Then txtPostAccDiff.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "DEPREC_VALUE_O")
   If stmp <> "" Then txtDeprecValue_O.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "DEPREC_VALUE_N")
   If stmp <> "" Then txtDeprecValue_N.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "DEVALUE_ACCR_O")
   If stmp <> "" Then txtDeValueACCR_O.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "DEVALUE_ACCR_N")
   If stmp <> "" Then txtDeValueACCR_N.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "ASSET_NET_VALUE_O")
   If stmp <> "" Then txtAssetNetValue_O.Text = Format_Number(stmp)
   stmp = SASDGetValue(gSaSc, rcode, "ASSET_NET_VALUE_N")
   If stmp <> "" Then txtAssetNetValue_N.Text = Format_Number(stmp)
   '==================================================
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   mDocStatus = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   Select Case mDocStatus
      Case "O"
         lblStatus.Caption = "สถานะ : จัดทำเอกสาร"
      Case "S"
         lblStatus.Caption = "สถานะ : ส่งข้อมูล (รอการยืนยัน)"
      Case "C"
         lblStatus.Caption = "สถานะ : ยืนยันปรับปรุงแล้ว"
      Case "N"
         lblStatus.Caption = "สถานะ : ไม่อนุมัติให้ปรับปรุง"
      Case Else:
         lblStatus.Caption = "สถานะ : "
   End Select


   
LoadEqdata = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadEqdata")
   Err.Raise gErrhandler.LastErrNo, "LoadEqdata", gErrhandler.LastErrMsg
End Function


Private Sub ClearAll()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtHeadDoc_no" Then obj.Text = ""
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 1
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = "__/__/____"
      End If
   Next obj
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearAll", gErrhandler.LastErrMsg
End Sub




