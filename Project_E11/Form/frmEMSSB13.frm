VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB13 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   16005
   ClientLeft      =   60
   ClientTop       =   0
   ClientWidth     =   11730
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   16005
   ScaleMode       =   0  'User
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancelApprove 
      Caption         =   "ยกเลิกตรวจรับ"
      Height          =   375
      Left            =   6920
      TabIndex        =   161
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "ตรวจรับ"
      Height          =   375
      Left            =   6920
      TabIndex        =   160
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdDebitReq 
      Caption         =   "ส่งหักงบฯ"
      Height          =   375
      Left            =   8280
      TabIndex        =   159
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancelDebitReq 
      Caption         =   "ยกเลิกส่งหักงบฯ"
      Height          =   375
      Left            =   8280
      TabIndex        =   158
      Top             =   6720
      Width           =   1300
   End
   Begin VB.Frame fraOrder 
      BackColor       =   &H00BCF9FE&
      Height          =   4305
      Left            =   150
      TabIndex        =   121
      Top             =   1940
      WhatsThisHelpID =   120
      Width           =   11445
      Begin VB.CommandButton cmdEditDetail 
         Caption         =   "แก้ไขรายการ"
         Height          =   315
         Left            =   9960
         TabIndex        =   122
         Top             =   3180
         Width           =   1365
      End
      Begin VB.CommandButton cmdAddDetail 
         Caption         =   "เพิ่มรายการ"
         Height          =   315
         Left            =   9960
         TabIndex        =   163
         Top             =   2820
         Width           =   1365
      End
      Begin VB.CommandButton cmdDeleteDetail 
         Caption         =   "ลบรายการ"
         Height          =   315
         Left            =   9960
         TabIndex        =   162
         Top             =   3540
         Width           =   1365
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1500
         Left            =   60
         TabIndex        =   123
         Top             =   1260
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   2646
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSSB13.frx":0000
         FormatStyle(2)  =   "frmEMSSB13.frx":015C
         FormatStyle(3)  =   "frmEMSSB13.frx":020C
         FormatStyle(4)  =   "frmEMSSB13.frx":02C0
         FormatStyle(5)  =   "frmEMSSB13.frx":0398
         FormatStyle(6)  =   "frmEMSSB13.frx":0450
         FormatStyle(7)  =   "frmEMSSB13.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB13.frx":0550
      End
      Begin EMS.SmartTextBox txtTotalInsurAmt 
         Height          =   315
         Left            =   6180
         TabIndex        =   124
         TabStop         =   0   'False
         Top             =   540
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtTotalQuantityAll 
         Height          =   315
         Left            =   6180
         TabIndex        =   125
         TabStop         =   0   'False
         Top             =   180
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtTotalPayAmt 
         Height          =   315
         Left            =   6180
         TabIndex        =   126
         TabStop         =   0   'False
         Top             =   900
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtInsurPer 
         Height          =   315
         Left            =   3975
         TabIndex        =   127
         TabStop         =   0   'False
         Top             =   540
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtTotalQuantity 
         Height          =   315
         Left            =   3975
         TabIndex        =   128
         TabStop         =   0   'False
         Top             =   180
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtPeriod 
         Height          =   315
         Left            =   1215
         TabIndex        =   129
         TabStop         =   0   'False
         Top             =   180
         Width           =   600
         _ExtentX        =   1058
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtRefQuantity 
         Height          =   315
         Left            =   1530
         TabIndex        =   130
         TabStop         =   0   'False
         Top             =   3180
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtRefPrice 
         Height          =   315
         Left            =   1530
         TabIndex        =   131
         TabStop         =   0   'False
         Top             =   3540
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtOrderDetail 
         Height          =   315
         Left            =   1530
         TabIndex        =   132
         TabStop         =   0   'False
         Top             =   2820
         Width           =   7995
         _ExtentX        =   14102
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtTotalRefPrice 
         Height          =   315
         Left            =   1530
         TabIndex        =   133
         TabStop         =   0   'False
         Top             =   3900
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtUnitName 
         Height          =   315
         Left            =   3555
         TabIndex        =   134
         TabStop         =   0   'False
         Top             =   3180
         Width           =   1200
         _ExtentX        =   2117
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
      Begin EMS.SmartTextBox txtRemainQuantity 
         Height          =   315
         Left            =   8325
         TabIndex        =   135
         TabStop         =   0   'False
         Top             =   3180
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtQuantity 
         Height          =   315
         Left            =   8325
         TabIndex        =   136
         Top             =   3540
         Width           =   1200
         _ExtentX        =   2117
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
      Begin EMS.SmartTextBox txtTotalPrice 
         Height          =   315
         Left            =   7530
         TabIndex        =   137
         TabStop         =   0   'False
         Top             =   3900
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtVat 
         Height          =   315
         Left            =   9120
         TabIndex        =   164
         TabStop         =   0   'False
         Top             =   180
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.Label lblVat 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ภาษี"
         Height          =   195
         Left            =   8730
         TabIndex        =   165
         Top             =   180
         Width           =   300
      End
      Begin VB.Label lblQuantityBath 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Height          =   195
         Left            =   9550
         TabIndex        =   157
         Top             =   3540
         Width           =   45
      End
      Begin VB.Label lblRemainQuantityBath 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Height          =   195
         Left            =   9550
         TabIndex        =   156
         Top             =   3180
         Width           =   45
      End
      Begin VB.Label lblTotalPriceBath 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   9615
         TabIndex        =   155
         Top             =   3900
         Width           =   285
      End
      Begin VB.Label lblTotalQuantityAll 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รวมทั้งสิ้น"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5430
         TabIndex        =   154
         Top             =   180
         Width           =   675
      End
      Begin VB.Label lblTotalInsurAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เป็นเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5535
         TabIndex        =   153
         Top             =   540
         Width           =   570
      End
      Begin VB.Label lblTotalPayAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รวมจำนวนเงินพร้อมภาษีมูลค่าเพิ่มที่ต้องจ่ายสุทธิ"
         Height          =   195
         Left            =   2745
         TabIndex        =   152
         Top             =   900
         Width           =   3360
      End
      Begin VB.Label lblInsurPer 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หักเงินประกันผลงานร้อยละ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2010
         TabIndex        =   151
         Top             =   540
         Width           =   1890
      End
      Begin VB.Label lblTotalQuantity2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชุด"
         Height          =   195
         Left            =   5070
         TabIndex        =   150
         Top             =   180
         Width           =   210
      End
      Begin VB.Label lblTotalQuantity 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รวมจำนวนที่ตรวจรับครั้งนี้"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2055
         TabIndex        =   149
         Top             =   180
         Width           =   1845
      End
      Begin VB.Label lblPeriod 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตรวจรับ งวดที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   148
         Top             =   180
         Width           =   990
      End
      Begin VB.Label lblTotalRefPriceBath 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   3600
         TabIndex        =   147
         Top             =   3900
         Width           =   285
      End
      Begin VB.Label lblTotalRefPrice 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รวมเป็นเงิน"
         Height          =   195
         Left            =   600
         TabIndex        =   146
         Top             =   3900
         Width           =   855
      End
      Begin VB.Label lblPriceBath 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   3600
         TabIndex        =   145
         Top             =   3540
         Width           =   285
      End
      Begin VB.Label lblRefQuantity 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนสั่งซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   600
         TabIndex        =   144
         Top             =   3180
         Width           =   855
      End
      Begin VB.Label lblRefPrice 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาหน่วยละ"
         Height          =   195
         Left            =   525
         TabIndex        =   143
         Top             =   3540
         Width           =   930
      End
      Begin VB.Label lblOrderDetail 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รายการสิ่งของ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   495
         TabIndex        =   142
         Top             =   2835
         Width           =   960
      End
      Begin VB.Label lblUnitName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วย"
         Height          =   195
         Left            =   3060
         TabIndex        =   141
         Top             =   3180
         Width           =   420
      End
      Begin VB.Label lblTotalPrice 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เป็นเงิน"
         Height          =   195
         Left            =   6885
         TabIndex        =   140
         Top             =   3900
         Width           =   570
      End
      Begin VB.Label lblRemainQuantity 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนคงเหลือจากการตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6090
         TabIndex        =   139
         Top             =   3180
         Width           =   2145
      End
      Begin VB.Label lblQuantity 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนที่ตรวจรับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7065
         TabIndex        =   138
         Top             =   3540
         Width           =   1170
      End
   End
   Begin VB.Frame fraContract 
      BackColor       =   &H00FFF0E1&
      Height          =   4305
      Left            =   90
      TabIndex        =   90
      Top             =   11460
      Width           =   11445
      Begin VB.CommandButton cmdGFDate 
         Height          =   315
         Left            =   9360
         Style           =   1  'Graphical
         TabIndex        =   91
         TabStop         =   0   'False
         Top             =   1380
         Width           =   375
      End
      Begin EMS.SmartTextBox txtPlanCode 
         Height          =   315
         Left            =   5580
         TabIndex        =   92
         Top             =   1020
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtMoneyCode 
         Height          =   315
         Left            =   5580
         TabIndex        =   93
         Top             =   1740
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtPlanName 
         Height          =   675
         Left            =   1980
         TabIndex        =   94
         Top             =   660
         Width           =   3540
         _ExtentX        =   6244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
         MultiLine       =   -1  'True
         ScrollBars      =   2
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
         Left            =   4845
         TabIndex        =   95
         Top             =   300
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin MSMask.MaskEdBox mskGFDate 
         Height          =   315
         Left            =   8220
         TabIndex        =   96
         Top             =   1380
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtFundCode 
         Height          =   315
         Left            =   5580
         TabIndex        =   97
         Top             =   1380
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtActCode 
         Height          =   315
         Left            =   5580
         TabIndex        =   98
         Top             =   2445
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtBudgetCode 
         Height          =   315
         Left            =   5580
         TabIndex        =   99
         Top             =   2805
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtFundReserveNo 
         Height          =   315
         Left            =   5580
         TabIndex        =   100
         Top             =   3165
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   20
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
      Begin EMS.SmartTextBox txtActName 
         Height          =   315
         Left            =   1980
         TabIndex        =   101
         Top             =   2445
         Width           =   3540
         _ExtentX        =   6244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtBudgetName 
         Height          =   315
         Left            =   1980
         TabIndex        =   102
         Top             =   2805
         Width           =   3540
         _ExtentX        =   6244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtAmount 
         Height          =   315
         Left            =   8220
         TabIndex        =   103
         TabStop         =   0   'False
         Top             =   660
         Width           =   1650
         _ExtentX        =   2910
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
      Begin EMS.SmartTextBox txtGFNo 
         Height          =   315
         Left            =   8220
         TabIndex        =   104
         Top             =   1020
         Width           =   2940
         _ExtentX        =   5186
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtPONo 
         Height          =   315
         Left            =   8220
         TabIndex        =   105
         Top             =   1740
         Width           =   2940
         _ExtentX        =   5186
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin VB.Label lblPlanName 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "แผนงาน"
         Height          =   195
         Left            =   1245
         TabIndex        =   119
         Top             =   660
         Width           =   675
      End
      Begin VB.Label lblMoneyCode 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสแหล่งของเงิน"
         Height          =   195
         Left            =   645
         TabIndex        =   118
         Top             =   1740
         Width           =   1275
      End
      Begin VB.Label lblBudget 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "รายการผูกพันงบประมาณ"
         Height          =   195
         Left            =   180
         TabIndex        =   117
         Top             =   2100
         Width           =   1740
      End
      Begin VB.Label lblCode 
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัส"
         Height          =   195
         Left            =   6195
         TabIndex        =   116
         Top             =   300
         Width           =   375
      End
      Begin VB.Label lblGFDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         Height          =   195
         Left            =   7650
         TabIndex        =   115
         Top             =   1380
         Width           =   495
      End
      Begin VB.Label lblBudgetYear 
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         Height          =   195
         Left            =   3885
         TabIndex        =   114
         Top             =   300
         Width           =   915
      End
      Begin VB.Label lblFundCode 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสศูนย์ต้นทุน"
         Height          =   195
         Left            =   615
         TabIndex        =   113
         Top             =   1380
         Width           =   1305
      End
      Begin VB.Label lblActCode 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสกิจกรรมหลัก"
         Height          =   195
         Left            =   180
         TabIndex        =   112
         Top             =   2445
         Width           =   1740
      End
      Begin VB.Label lblBudgetCode 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสงบประมาณ"
         Height          =   195
         Left            =   180
         TabIndex        =   111
         Top             =   2805
         Width           =   1740
      End
      Begin VB.Label lblFundReserveNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสารสำรองเงิน"
         Height          =   195
         Left            =   180
         TabIndex        =   110
         Top             =   3165
         Width           =   1740
      End
      Begin VB.Label lblAmount 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงิน"
         Height          =   195
         Left            =   7360
         TabIndex        =   109
         Top             =   660
         Width           =   795
      End
      Begin VB.Label lblGFNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF"
         Height          =   195
         Left            =   7350
         TabIndex        =   108
         Top             =   1020
         Width           =   795
      End
      Begin VB.Label lblPONo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ PO"
         Height          =   195
         Left            =   7360
         TabIndex        =   107
         Top             =   1740
         Width           =   795
      End
      Begin VB.Label lblAmountBath 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   9810
         TabIndex        =   106
         Top             =   660
         Width           =   435
      End
   End
   Begin VB.Frame fraConsign 
      BackColor       =   &H00FFF0E1&
      Height          =   4305
      Left            =   60
      TabIndex        =   44
      Top             =   7125
      Width           =   11445
      Begin VB.CommandButton cmdMofDocDate 
         Height          =   300
         Left            =   10965
         Style           =   1  'Graphical
         TabIndex        =   83
         TabStop         =   0   'False
         Top             =   1100
         Width           =   375
      End
      Begin VB.Frame fraConsignee 
         BackColor       =   &H00FFF0E1&
         Caption         =   "สำหรับเจ้าหน้าที่ศูนย์เครื่องจักรกลผู้รับพัสดุ"
         Height          =   1380
         Left            =   120
         TabIndex        =   75
         Top             =   2800
         Width           =   6060
         Begin VB.CommandButton cmdConsigneeDate 
            Height          =   300
            Left            =   4065
            Style           =   1  'Graphical
            TabIndex        =   76
            Top             =   920
            Width           =   375
         End
         Begin EMS.ComboSelect cboConsigneeName 
            Height          =   315
            Left            =   210
            TabIndex        =   77
            Top             =   555
            Width           =   2715
            _ExtentX        =   4789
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
         Begin EMS.SmartTextBox txtConsigneePos 
            Height          =   315
            Left            =   3000
            TabIndex        =   78
            Top             =   555
            Width           =   2775
            _ExtentX        =   4895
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
         Begin MSMask.MaskEdBox mskConsigneeDate 
            Height          =   300
            Left            =   3000
            TabIndex        =   79
            Top             =   915
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblConsigneeDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ตรวจรับ"
            Height          =   255
            Left            =   2010
            TabIndex        =   82
            Top             =   915
            Width           =   915
         End
         Begin VB.Label lblConsigneeName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1350
            TabIndex        =   81
            Top             =   285
            Width           =   315
         End
         Begin VB.Label lblConsigneePos 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3990
            TabIndex        =   80
            Top             =   285
            Width           =   735
         End
      End
      Begin VB.Frame fraCommittee 
         BackColor       =   &H00FFF0E1&
         Caption         =   "รายชื่อคณะกรรมการตรวจรับพัสดุ"
         Height          =   2535
         Left            =   120
         TabIndex        =   51
         Top             =   150
         Width           =   6060
         Begin EMS.SmartTextBox txtCommitteeName1 
            Height          =   315
            Left            =   240
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   570
            Width           =   2000
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtCommitteeName2 
            Height          =   315
            Left            =   240
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   945
            Width           =   1995
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtCommitteeName3 
            Height          =   315
            Left            =   240
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1995
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtCommitteePos1 
            Height          =   315
            Left            =   2280
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   570
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtCommitteePos2 
            Height          =   315
            Left            =   2280
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   945
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtCommitteePos3 
            Height          =   315
            Left            =   2280
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtCommitteeRes1 
            Height          =   315
            Left            =   4230
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   570
            Width           =   1695
            _ExtentX        =   2990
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
         Begin EMS.SmartTextBox txtCommitteeRes2 
            Height          =   315
            Left            =   4230
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   945
            Width           =   1695
            _ExtentX        =   2990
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
         Begin EMS.SmartTextBox txtCommitteeRes3 
            Height          =   315
            Left            =   4230
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1695
            _ExtentX        =   2990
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
         Begin EMS.SmartTextBox txtCommitteeName4 
            Height          =   315
            Left            =   240
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   1680
            Width           =   1995
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtCommitteePos4 
            Height          =   315
            Left            =   2280
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   1680
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtCommitteeRes4 
            Height          =   315
            Left            =   4230
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   1680
            Width           =   1695
            _ExtentX        =   2990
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
         Begin EMS.SmartTextBox txtCommitteeName5 
            Height          =   315
            Left            =   240
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   2040
            Width           =   1995
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtCommitteePos5 
            Height          =   315
            Left            =   2280
            TabIndex        =   65
            TabStop         =   0   'False
            Top             =   2040
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtCommitteeRes5 
            Height          =   315
            Left            =   4230
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   2040
            Width           =   1695
            _ExtentX        =   2990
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
         Begin VB.Label lblRes 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ"
            Height          =   255
            Left            =   4500
            TabIndex        =   74
            Top             =   270
            Width           =   1155
         End
         Begin VB.Label lblCommit3 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            Height          =   255
            Left            =   60
            TabIndex        =   73
            Top             =   1320
            Width           =   315
         End
         Begin VB.Label lblCommit2 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            Height          =   255
            Left            =   60
            TabIndex        =   72
            Top             =   945
            Width           =   315
         End
         Begin VB.Label lblCommit1 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            Height          =   255
            Left            =   60
            TabIndex        =   71
            Top             =   570
            Width           =   105
         End
         Begin VB.Label lblPos 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   255
            Left            =   2820
            TabIndex        =   70
            Top             =   270
            Width           =   735
         End
         Begin VB.Label lblName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ"
            Height          =   255
            Left            =   1100
            TabIndex        =   69
            Top             =   270
            Width           =   315
         End
         Begin VB.Label lblCommit4 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            Height          =   255
            Left            =   60
            TabIndex        =   68
            Top             =   1680
            Width           =   315
         End
         Begin VB.Label lblCommit5 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "5"
            Height          =   255
            Left            =   60
            TabIndex        =   67
            Top             =   2040
            Width           =   315
         End
      End
      Begin VB.Frame fraFine 
         BackColor       =   &H00FFF0E1&
         Caption         =   "ค่าปรับ"
         Height          =   1395
         Left            =   6300
         TabIndex        =   45
         Top             =   2800
         Width           =   5000
         Begin VB.CommandButton cmdFine 
            Caption         =   "รายละเอียดค่าปรับ"
            Height          =   315
            Left            =   2760
            TabIndex        =   46
            Top             =   420
            Width           =   1965
         End
         Begin EMS.SmartTextBox txtFineAmount 
            Height          =   315
            Left            =   1020
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   420
            Width           =   1380
            _ExtentX        =   2434
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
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
         Begin EMS.SmartTextBox txtFineRemark 
            Height          =   315
            Left            =   1020
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   780
            Width           =   3705
            _ExtentX        =   6535
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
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
         Begin VB.Label lblFineRemark 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   255
            Left            =   240
            TabIndex        =   50
            Top             =   780
            Width           =   735
         End
         Begin VB.Label lblFineAmount 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าปรับ"
            Height          =   255
            Left            =   240
            TabIndex        =   49
            Top             =   450
            Width           =   735
         End
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   6975
         TabIndex        =   84
         Top             =   1455
         Width           =   4350
         _ExtentX        =   7673
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin MSMask.MaskEdBox mskMofDocDate 
         Height          =   300
         Left            =   9855
         TabIndex        =   85
         Top             =   1095
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMofDocNo 
         Height          =   315
         Left            =   6975
         TabIndex        =   86
         Top             =   1095
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin VB.Label lblMofDocNo 
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ฎีกา"
         Height          =   255
         Left            =   6270
         TabIndex        =   89
         Top             =   1095
         Width           =   645
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   255
         Left            =   6210
         TabIndex        =   88
         Top             =   1455
         Width           =   705
      End
      Begin VB.Label lblMofDocDate 
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ฎีกา"
         Height          =   255
         Left            =   9180
         TabIndex        =   87
         Top             =   1095
         Width           =   630
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4155
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5540
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   50
      TabIndex        =   16
      Top             =   -90
      Width           =   11655
      Begin EMS_Control.SmartTab tabMenu 
         Height          =   315
         Left            =   100
         TabIndex        =   6
         Top             =   1710
         Width           =   2385
         _ExtentX        =   4207
         _ExtentY        =   556
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.OptionButton optF128 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิง พ.1-28"
         Height          =   315
         Left            =   9300
         TabIndex        =   43
         Top             =   150
         Width           =   1215
      End
      Begin VB.OptionButton optF109 
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิงสัญญา"
         Height          =   315
         Left            =   7410
         TabIndex        =   42
         Top             =   150
         Width           =   1575
      End
      Begin VB.CommandButton cmdRefDoc 
         Caption         =   "..."
         Height          =   315
         Left            =   9600
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   510
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF101Date 
         Height          =   315
         Left            =   10455
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   870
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
      Begin VB.CommandButton cmdExpireDate 
         Height          =   300
         Left            =   2955
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   870
         Width           =   375
      End
      Begin VB.CommandButton cmdF1281 
         Caption         =   "..."
         Height          =   300
         Left            =   4050
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CommandButton cmdF1281Date 
         Height          =   300
         Left            =   2955
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   510
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF1281 
         Height          =   315
         Left            =   1830
         TabIndex        =   0
         Top             =   150
         Width           =   2175
         _ExtentX        =   3836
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
      Begin EMS.SmartTextBox txtUpdateDatetime 
         Height          =   315
         Left            =   9705
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   6380
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
         Left            =   6390
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   6380
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
         Left            =   645
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   6380
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtConLoc 
         Height          =   315
         Left            =   1830
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1230
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   40
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtF101 
         Height          =   315
         Left            =   7410
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   870
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin MSMask.MaskEdBox mskF1281Date 
         Height          =   315
         Left            =   1830
         TabIndex        =   2
         Top             =   510
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtTypeDesc 
         Height          =   315
         Left            =   7410
         TabIndex        =   30
         Top             =   1230
         Width           =   4080
         _ExtentX        =   7197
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
      Begin MSMask.MaskEdBox mskExpireDate 
         Height          =   315
         Left            =   1830
         TabIndex        =   5
         Top             =   870
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRefDoc 
         Height          =   315
         Left            =   7410
         TabIndex        =   33
         Top             =   510
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtCreateDatetime 
         Height          =   315
         Left            =   3720
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   6375
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtRefDocDate 
         Height          =   315
         Left            =   10455
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   510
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
      Begin EMS.SmartTextBox txtRecSeqNo 
         Height          =   315
         Left            =   4770
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   870
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   40
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ - ยังไม่ตรวจรับ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   9150
         TabIndex        =   120
         Top             =   1650
         Width           =   2325
      End
      Begin VB.Label lblRecSeqNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตรวจรับครั้งที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3750
         TabIndex        =   40
         Top             =   870
         Width           =   945
      End
      Begin VB.Label lblRefDoc 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงสัญญาเลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6135
         TabIndex        =   35
         Top             =   510
         Width           =   1200
      End
      Begin VB.Label lblRefDocDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   195
         Left            =   9960
         TabIndex        =   34
         Top             =   510
         Width           =   435
      End
      Begin VB.Label lblF101Date 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   195
         Left            =   9960
         TabIndex        =   32
         Top             =   870
         Width           =   435
      End
      Begin VB.Label lblTypeDesc 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภท"
         Height          =   195
         Left            =   6300
         TabIndex        =   31
         Top             =   1230
         Width           =   1035
      End
      Begin VB.Label lblF101 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ(พ.1-01) เลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5760
         TabIndex        =   29
         Top             =   870
         Width           =   1575
      End
      Begin VB.Label lblConLoc 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตรวจรับแล้วส่งพัสดุไปที่"
         Height          =   195
         Left            =   60
         TabIndex        =   27
         Top             =   1230
         Width           =   1695
      End
      Begin VB.Label lblExpireDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันสิ้นสุดการส่งมอบ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   405
         TabIndex        =   26
         Top             =   870
         Width           =   1335
      End
      Begin VB.Label lblF1281Date 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1140
         TabIndex        =   25
         Top             =   510
         Width           =   615
      End
      Begin VB.Label lblUpdateUser 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5640
         TabIndex        =   23
         Top             =   6380
         Width           =   855
      End
      Begin VB.Label lblUserDatetime 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8730
         TabIndex        =   22
         Top             =   6375
         Width           =   1095
      End
      Begin VB.Label lblCreateDatetime 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   3000
         TabIndex        =   21
         Top             =   6375
         Width           =   1095
      End
      Begin VB.Label lblCreateUser 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   135
         TabIndex        =   20
         Top             =   6380
         Width           =   585
      End
      Begin VB.Label lblF1281 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบตรวจรับเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   480
         TabIndex        =   24
         Top             =   150
         Width           =   1275
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSB13"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB13"
Private Const FORM_TITLE = "การตรวจรับพัสดุ (พ.1-28/1)"
Private Const SCREEN_ID = "EMSSB13"
Private mSCREEN_NO As String

Private Const TAB_ORDER As String = "รายการตรวจรับ"
Private Const TAB_CONSIGN As String = "สำหรับเจ้าหน้าที่ผู้รับพัสดุ"
Private Const TAB_CONTRACT As String = "สำหรับเจ้าหน้าที่ผู้ทำสัญญา"

Private Const LABEL_REF_F109 As String = "อ้างอิงสัญญาเลขที่"
Private Const LABEL_REF_F128 As String = "อ้างอิง พ.1-28 เลขที่"

Private Const LABEL_DOC_STATUS As String = "สถานะ - "
Private Const LABEL_DOC_STATUS_Y As String = "ตรวจรับแล้ว"
Private Const LABEL_DOC_STATUS_N As String = "รอตรวจรับ"

Private Const GET_TYPE As String = "1"
Private Const REF_TYPE As String = "2"

Private Const REF_TYPE_F109 As String = "1"
Private Const REF_TYPE_F128 As String = "2"

Private WithEvents frmDetail As frmEMSSB14
Attribute frmDetail.VB_VarHelpID = -1

Private f1281_service As clsF1281_DAO
Private f1281_data As clsF1281_DTO

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private FormMode As Enum_ScrMode

Private currTopPos As Double
Private currLeftPos As Double

Private blnVisFrame() As Boolean

Private Enum TAB_FORM
   COL_ORDER = 0
   COL_CONSIGN
   COL_CONTRACT
   COL_COUNT
End Enum

Private Enum GRID_DATA
   COL_ORDER_DETAIL = 0
   COL_REF_QUANTITY
   COL_UNIT_NAME
   COL_REF_PRICE
   COL_REMAIN_QTY
   COL_QUANTITY
   COL_TOT_REMAIN
   COL_F1281_D_ID
   COL_F109_D_ID
   COL_F128_D_ID
   COL_UNIT_ID
   COL_TOTAL_PRICE
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   F1281_NO_DOC
   REF
   REF_NO_DOC
   TOTAL_AMOUNT
   GRID_ORDER
   GRID_SELECT
   CONSIGN
   CONSIGN_POS
   CONSIGN_FINE
End Enum

Private Enum APPROVE_SERVICE_OPTION
   REQ_APPROVE = 1
   CANCEL_APPROVE
End Enum

Private Enum DEBIT_SERVICE_OPTION
   REQ_DEBIT = 1
   CANCEL_DEBIT
End Enum

Private Sub cboConsigneeName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   'Call SetLabelConsignee
   
   f1281_data.SET_CONSIGNEE_POS = ""
   Call SetUI(CONSIGN_POS)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboConsigneeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboConsigneeName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   'Call SetLabelConsignee
   
   f1281_data.SET_CONSIGNEE_POS = cboConsigneeName.Text2
   Call SetUI(CONSIGN_POS)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboConsigneeName_Click")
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
   
   Call ClearUI
   Call SetDocStatus
   
   FormMode = Add
   Call SetFormMode(FormMode)
   Call SetLabelConsignee
   Call SetRefDocOption
   
   If Not tabMenu.Selected(TAB_FORM.COL_ORDER) Then
      Call SetFrameSelect(TAB_FORM.COL_ORDER)
   End If
   
   Call SetFocusControl(txtF1281)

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

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
     
   If Not LstRefDetail Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   
   For i = 1 To f1281_data.GET_F1281_ARRAY_D.ItemCount
      If val(f1281_data.GET_F1281_ARRAY_D.data(i, GET_F1281.COL_QUANTITY)) > 0 Then
         f1281_data.GET_F1281_ARRAY_D.data(i, GET_F1281.COL_TOT_REMAIN) = _
         CStr(val(f1281_data.GET_F1281_ARRAY_D.data(i, GET_F1281.COL_QUANTITY)) * _
         val(f1281_data.GET_F1281_ARRAY_D.data(i, GET_F1281.COL_REF_PRICE)))
      End If
   Next
   
   Call SetUI(GRID_ORDER)
   Call CalculateTotal
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
     
   FormMode = accept
   Call SetFormMode(FormMode)
   Call SetLabelConsignee
   
   If Not tabMenu.Selected(COL_CONSIGN) Then
      Call SetFrameSelect(COL_CONSIGN)
   End If
   
   Call SetFocusControl(cboConsigneeName)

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Select Case FormMode
      Case Enum_ScrMode.Add
         Call ClearUI
         Call SetDocStatus
         Call SetDebitStatus
      
         FormMode = initial
         Call SetFormMode(FormMode)
      
         If Not tabMenu.Selected(TAB_FORM.COL_ORDER) Then
            Call SetFrameSelect(TAB_FORM.COL_ORDER)
         End If
         
         Call SetFocusControl(txtF1281)
         
      Case Enum_ScrMode.edit
         Call ClearUI
         f1281_data.SET_F1281_NO = f1281_data.GET_LAST_F1281_NO
         
         If Not GetF1281 Then
            Call ClearUI
            Call SetDocStatus
            Call SetDebitStatus
            Call SetRefDocOption
            
            FormMode = initial
            Call SetFormMode(FormMode)
            
            If Not tabMenu.Selected(TAB_FORM.COL_ORDER) Then
               Call SetFrameSelect(TAB_FORM.COL_ORDER)
            End If
            
            GoTo BEFORE_EXIT
         End If
         
         Call AfterGetData
         
      Case Enum_ScrMode.accept
         Call ClearUI(CONSIGN)
      
         FormMode = Ready
         Call SetFormMode(FormMode)
         Call SetLabelConsignee
   End Select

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

Private Sub cmdCancelApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ApprF1281(CANCEL_DEBIT) Then GoTo BEFORE_EXIT
   
   Call ClearUI(CONSIGN)
   
   FormMode = Ready
   Call SetFormMode(FormMode)
   Call SetLabelConsignee

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelDebitReq_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not SendF1281(CANCEL_DEBIT) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDebitReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConsigneeDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskConsigneeDate)
   Call SetHighLightMaskEdBox(mskConsigneeDate)
   Call SetFocusControl(mskConsigneeDate)
   
   'Call SetLabelConsignee

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConsigneeDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDebitReq_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SendF1281(REQ_DEBIT) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDebitReq_Click")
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm) _
            , vbYesNo + vbQuestion + vbDefaultButton2 _
            , MSG_TITLE_QUESTION) _
            = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteF1281() Then GoTo BEFORE_EXIT
   
   Call ClearUI
   Call SetDocStatus
   Call SetDebitStatus
   Call SetRefDocOption
   
   FormMode = initial
   Call SetFormMode(FormMode)
   
   If Not tabMenu.Selected(TAB_FORM.COL_ORDER) Then
      Call SetFrameSelect(TAB_FORM.COL_ORDER)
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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim rowSelect As Integer
   
   Dim delID As String
   Dim delCol As Integer
   Dim delCnt As Integer
   
   rowSelect = grdData.row
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         delCol = GRID_DATA.COL_F109_D_ID
      
      Case REF_TYPE_F128
         delCol = GRID_DATA.COL_F128_D_ID
   End Select
   
   If FormMode = edit Then
      delID = f1281_data.GET_REF_DEL_ID & mCArray.data(rowSelect, delCol) & "|"
      delCnt = val(f1281_data.GET_REC_DEL_COUNT) + 1
      
      f1281_data.SET_REF_DEL_ID = delID
      f1281_data.SET_REC_DEL_COUNT = delCnt
   End If
   
   Call f1281_data.GET_F1281_ARRAY_D.Remove(rowSelect)
   
   Call SetUI(GRID_ORDER)
   
   If mCArray.ItemCount > 0 And grdData.row > 0 Then
      grdData.row = IIf(mCArray.ItemCount < rowSelect, _
                        mCArray.ItemCount, rowSelect)
   End If
   
   Call SetUI(GRID_SELECT)
   Call HaveData
   Call CalculateTotal
   
   Call SetFocusControl(cmdAddDetail)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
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
   
   FormMode = edit
   Call SetFormMode(FormMode)
   Call SetEditFlag
   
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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDtl Then GoTo BEFORE_EXIT
   
   Call ModifyGridData(grdData.row)
   Call CalculateTotal
   
   Call SetFocusControl(txtQuantity)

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

Private Sub cmdExpireDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskExpireDate)
   Call SetHighLightMaskEdBox(mskExpireDate)
   Call SetFocusControl(mskExpireDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExpireDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF1281_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstF1281 Then GoTo BEFORE_EXIT
   If Not GetF1281 Then GoTo BEFORE_EXIT
   Call AfterGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF1281_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF1281Date_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskF1281Date)
   Call SetHighLightMaskEdBox(mskF1281Date)
   Call SetFocusControl(mskF1281Date)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF1281Date_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdGFDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskGFDate)
   Call SetHighLightMaskEdBox(mskGFDate)
   Call SetFocusControl(mskGFDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGFDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMofDocDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskMofDocDate)
   Call SetHighLightMaskEdBox(mskMofDocDate)
   Call SetFocusControl(mskMofDocDate)
   
   Call SetLabelMofDoc

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMofDocDate_Click")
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
   
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRepEMSFB09
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRepEMSFB09
   
   Call Load(frmPrev)
   
   clsRpt.SET_VSP = frmPrev.mSVSP
   clsRpt.SET_F128_1_ID = f1281_data.GET_F1281_ID
   
   If Not clsRpt.Preview Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPrev, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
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

Private Sub cmdRefDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearUI(GRID_ORDER)
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         If Not LstF109 Then GoTo BEFORE_EXIT
         If Not GetRefF109 Then GoTo BEFORE_EXIT
         
      Case REF_TYPE_F128
         If Not LstF128 Then GoTo BEFORE_EXIT
         If Not GetRefF128 Then GoTo BEFORE_EXIT
   End Select
   
   Dim blnCalTotal As Boolean
   
   If f1281_data.GET_PAY_TYPE = E11_PAY_TYPE_FULL Then
      If Not LstRefDetail Then GoTo BEFORE_EXIT
      Call ModifyF128PayFull
      
      blnCalTotal = True
   End If
   
   Call SetUI(REF)
   Call SetRefDocPayType
   Call HaveData
   
   If blnCalTotal Then Call CalculateTotal
   
   Call SetFocusControl(txtRefDoc)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRefDoc_Click")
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

   If Not Validate Then GoTo BEFORE_EXIT
   
   Call GetUI
   
   If Not SaveF1281 Then GoTo BEFORE_EXIT
   
   If Not GetF1281() Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstF1281 Then GoTo BEFORE_EXIT
   If Not GetF1281 Then GoTo BEFORE_EXIT
   Call AfterGetData

BEFORE_EXIT:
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

Private Sub cmdFine_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not GetFine Then GoTo BEFORE_EXIT
   
   Set frmDetail = New frmEMSSB14
   
   'frmDetail.SET_BLN_EDIT_MODE = IIf(FormMode = edit, True, False)
   frmDetail.SET_DATA = f1281_data.GET_F140_141
   frmDetail.SET_DEBIT_STATUS = f1281_data.GET_DEBIT_STATUS
   
   Call Openform_Child(frmDetail, , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFine_Click")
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

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   'Call Refresh_Tab_Control(Me)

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO

   'Call SetServiceCode
   
   Call InitForm_Style(Me, True, True, True)
   Call LoadControl
   Call initGrid

   FormMode = initial
   Call SetFormMode(FormMode)
   Call SetFrameSelect(TAB_FORM.COL_ORDER)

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

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set f1281_service = Nothing
   Set f1281_data = Nothing
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนสั่งซื้อ", 8, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาหน่วยละ", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือจากการตรวจรับ(ครั้งก่อน)", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ตรวจรับ(ครั้งนี้)", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เป็นเงิน", 15, jgexAlignRight)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 310)
   Call mCArray.init(GRID_DATA.COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim Index As Integer
   
   Set f1281_service = New clsF1281_DAO
   Set f1281_data = New clsF1281_DTO
   
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   
   Call SetTabIndex(txtF1281, Index)
   Call SetTabIndex(cmdF1281, Index)
   Call SetTabIndex(optF109, Index)
   Call SetTabIndex(optF128, Index)
   Call SetTabIndex(mskF1281Date, Index)
   Call SetTabIndex(cmdF1281Date, Index)
   Call SetTabIndex(txtRefDoc, Index)
   Call SetTabIndex(cmdRefDoc, Index)
   Call SetTabIndex(mskExpireDate, Index)
   Call SetTabIndex(cmdExpireDate, Index)
   Call SetTabIndex(txtTypeDesc, Index)
   Call SetTabIndex(tabMenu, Index)
   Call SetTabIndex(grdData, Index)
   Call SetTabIndex(txtQuantity, Index)
   
   Call SetTabIndex(cmdAddDetail, Index)
   Call SetTabIndex(cmdEditDetail, Index)
   Call SetTabIndex(cmdDeleteDetail, Index)
   
   Call SetTabIndex(txtMofDocNo, Index)
   Call SetTabIndex(mskMofDocDate, Index)
   Call SetTabIndex(cmdMofDocDate, Index)
   Call SetTabIndex(txtRemark, Index)
   Call SetTabIndex(cboConsigneeName, Index)
   Call SetTabIndex(txtConsigneePos, Index)
   Call SetTabIndex(mskConsigneeDate, Index)
   Call SetTabIndex(cmdConsigneeDate, Index)
   Call SetTabIndex(cmdFine, Index)
   Call SetTabIndex(txtBudgetYear, Index)
   Call SetTabIndex(txtPlanName, Index)
   Call SetTabIndex(txtPlanCode, Index)
   Call SetTabIndex(txtGFNo, Index)
   Call SetTabIndex(txtFundCode, Index)
   Call SetTabIndex(mskGFDate, Index)
   Call SetTabIndex(cmdGFDate, Index)
   Call SetTabIndex(txtMoneyCode, Index)
   Call SetTabIndex(txtPONo, Index)
   Call SetTabIndex(txtActName, Index)
   Call SetTabIndex(txtActCode, Index)
   Call SetTabIndex(txtBudgetName, Index)
   Call SetTabIndex(txtBudgetCode, Index)
   Call SetTabIndex(txtFundReserveNo, Index)

   Call SetTabIndex(cmdAdd, Index)
   Call SetTabIndex(cmdEdit, Index)
   Call SetTabIndex(cmdDelete, Index)
   Call SetTabIndex(cmdSearch, Index)
   Call SetTabIndex(cmdPrint, Index)
   Call SetTabIndex(cmdPrint, Index)
   Call SetTabIndex(cmdApprove, Index)
   Call SetTabIndex(cmdCancelApprove, Index)
   Call SetTabIndex(cmdDebitReq, Index)
   Call SetTabIndex(cmdCancelDebitReq, Index)
   Call SetTabIndex(cmdCancel, Index)
   Call SetTabIndex(cmdExit, Index)

   Call SetTextBoxProperty(txtF1281, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtRefDoc, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtTypeDesc, 250, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtQuantity, 6, eNumberHasComma, vbRightJustify, "999999")

   Call SetTextBoxProperty(txtMofDocNo, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtRemark, 250, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtConsigneePos, 100, eNormal, vbLeftJustify)
   
   Call SetTextBoxProperty(txtBudgetYear, 4, eNumberOnly, vbCenter, "9999")
   Call SetTextBoxProperty(txtPlanName, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtPlanCode, 16, eNormal, vbRightJustify)
   Call SetTextBoxProperty(txtGFNo, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtFundCode, 16, eNormal, vbRightJustify)
   Call SetTextBoxProperty(txtMoneyCode, 16, eNormal, vbRightJustify)
   Call SetTextBoxProperty(txtPONo, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtActName, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtActCode, 36, eNormal, vbRightJustify)
   Call SetTextBoxProperty(txtBudgetName, 100, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtBudgetCode, 16, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtFundReserveNo, 20, eNormal, vbLeftJustify)

   cboConsigneeName.Clone = gCboOfficer
   cboConsigneeName.LockLevel = cbsOffice
   cboConsigneeName.roleName = lblConsigneeName.Caption

   mskF1281Date.Text = gConstMskDate
   mskExpireDate.Text = gConstMskDate
   mskMofDocDate.Text = gConstMskDate
   mskConsigneeDate.Text = gConstMskDate
   mskGFDate.Text = gConstMskDate

   cmdF1281Date.Picture = LoadResPicture("CALENDAR", 0)
   cmdExpireDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdMofDocDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdConsigneeDate.Picture = LoadResPicture("CALENDAR", 0)
   cmdGFDate.Picture = LoadResPicture("CALENDAR", 0)

   fraOrder.BackColor = COLOR_TAB_PANEL
   fraConsign.BackColor = COLOR_TAB_PANEL
   fraCommittee.BackColor = COLOR_TAB_PANEL
   fraConsignee.BackColor = COLOR_TAB_PANEL
   fraFine.BackColor = COLOR_TAB_PANEL
   fraContract.BackColor = COLOR_TAB_PANEL

   currTopPos = fraOrder.Top
   currLeftPos = fraOrder.Left
   fraConsign.Top = currTopPos
   fraConsign.Left = currLeftPos
   fraContract.Top = currTopPos
   fraContract.Left = currLeftPos
   ReDim blnVisFrame(TAB_FORM.COL_COUNT) As Boolean

   tabMenu.FixWidth = False
   tabMenu.TabStop = True
   
   Call tabMenu.AddMenu(TAB_ORDER)
   Call tabMenu.AddMenu(TAB_CONSIGN)
   Call tabMenu.AddMenu(TAB_CONTRACT)
   Call tabMenu.ShowMenu
   
   f1281_data.SET_REC_DEL_COUNT = 0
   f1281_data.SET_REF_TYPE = REF_TYPE_F109
   optF109.value = True
   optF109.BackColor = COLOR_BACKGROUND
   optF128.BackColor = COLOR_BACKGROUND
   
   currTopPos = cmdEditDetail.Top
   currLeftPos = cmdEditDetail.Left
   
   Call SetRefDocOption
   Call SetDocStatus
   Call SetDebitStatus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex(frmUI As control, ByRef Index As Integer, Optional ByVal TabStop As Boolean = True)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is Frame And _
      Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT

   If Index < 0 Then GoTo BEFORE_EXIT

   frmUI.tabIndex = Index
   frmUI.TabStop = TabStop

   Index = Index + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextBoxProperty(txtUI As SmartTextBox, _
                               ByVal maxLength As Integer, _
                               ByVal inputStyle As eInputStyle, _
                               ByVal alignMent As AlignmentConstants, _
                               Optional ByVal maxVal As String = gConstFormat_16Digit)
On Error GoTo ErrHandle

   txtUI.maxLength = maxLength
   txtUI.inputStyle = inputStyle
   txtUI.alignMent = alignMent

   If inputStyle = eNumberOnly Or inputStyle = eNumberHasComma Then
      If maxVal = gConstFormat_16Digit Then maxVal = gConstFormat_14
      txtUI.MaxValue = CLng(maxVal)
   ElseIf inputStyle = eCurrency Or inputStyle = eFloating Then
      txtUI.MaxValue = CDbl(maxVal)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextBoxProperty")
   Err.Raise gErrhandler.LastErrNo, "SetTextBoxProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnAccept As Boolean
   
   Dim blnHaveData As Boolean

   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True

      Case Enum_ScrMode.Add
         blnAdd = True

      Case Enum_ScrMode.edit
         blnEdit = True

      Case Enum_ScrMode.Ready
         blnReady = True
         
      Case Enum_ScrMode.accept
         blnAccept = True
   End Select

   If mCArray.ItemCount > 0 Then blnHaveData = True

   txtF1281.Locked = blnAccept
   cmdF1281.Enabled = blnInit Or blnReady
   optF109.Enabled = blnAdd
   optF128.Enabled = blnAdd
   mskF1281Date.Enabled = blnAdd Or blnEdit
   cmdF1281Date.Enabled = blnAdd Or blnEdit
   txtRefDoc.Locked = Not blnAdd
   cmdRefDoc.Enabled = blnAdd
   mskExpireDate.Enabled = blnAdd Or blnEdit
   cmdExpireDate.Enabled = blnAdd Or blnEdit
   txtTypeDesc.Locked = blnInit Or blnReady Or blnAccept

   grdData.Enabled = Not blnInit And blnHaveData
   txtQuantity.Locked = blnInit Or blnReady Or blnAccept Or Not blnHaveData
   cmdAddDetail.Enabled = blnEdit
   cmdEditDetail.Enabled = (blnAdd Or blnEdit) And blnHaveData
   cmdDeleteDetail.Enabled = (blnAdd Or blnEdit) And blnHaveData

   txtMofDocNo.Locked = blnInit Or blnReady Or blnAccept
   mskMofDocDate.Enabled = blnAdd Or blnEdit
   cmdMofDocDate.Enabled = blnAdd Or blnEdit
   txtRemark.Locked = blnInit Or blnReady Or blnAccept
   cboConsigneeName.Enabled = blnAccept
   txtConsigneePos.Locked = Not blnAccept
   mskConsigneeDate.Enabled = blnAccept
   cmdConsigneeDate.Enabled = blnAccept
   cmdFine.Enabled = (blnEdit Or blnReady) And blnHaveData

   txtBudgetYear.Locked = blnInit Or blnReady Or blnAccept
   txtPlanName.Locked = blnInit Or blnReady Or blnAccept
   txtGFNo.Locked = blnInit Or blnReady Or blnAccept
   mskGFDate.Enabled = blnAdd Or blnEdit
   cmdGFDate.Enabled = blnAdd Or blnEdit
   txtPONo.Locked = blnInit Or blnReady Or blnAccept
   txtActName.Locked = blnInit Or blnReady Or blnAccept
   txtBudgetName.Locked = blnInit Or blnReady Or blnAccept
   txtBudgetCode.Locked = blnInit Or blnReady Or blnAccept
   txtFundReserveNo.Locked = blnInit Or blnReady Or blnAccept

   txtPlanCode.Locked = True
   txtFundCode.Locked = True
   txtMoneyCode.Locked = True
   txtActCode.Locked = True

   cmdAdd.Enabled = blnInit Or blnReady
   cmdEdit.Enabled = blnReady
   cmdDelete.Enabled = blnReady
   cmdSearch.Enabled = blnInit Or blnReady
   cmdPrint.Enabled = blnReady
   cmdSave.Enabled = blnAdd Or blnEdit Or blnAccept
   cmdCancel.Enabled = blnAdd Or blnEdit Or blnAccept
   cmdExit.Enabled = blnInit Or blnReady

   cmdAdd.Visible = Not blnEdit And Not blnAccept
   cmdEdit.Visible = blnEdit Or blnReady
   cmdDelete.Visible = blnReady
   cmdSearch.Visible = blnInit Or blnReady
   cmdPrint.Visible = blnReady
   cmdSave.Visible = blnAdd Or blnEdit Or blnAccept
   cmdCancel.Visible = blnAdd Or blnEdit Or blnAccept
   cmdExit.Visible = blnInit Or blnReady
   
   Call SetDocStatus
   Call SetDebitStatus
   Call SetEnableServiceCode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusControl(frmUI As control)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT
      
   If Not mLock Is Nothing Then mLock.UnlockUI
   If frmUI.Visible And frmUI.Enabled Then
      frmUI.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusControl")
   Err.Raise gErrhandler.LastErrNo, "SetFocusControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetFrameSelect(ByVal selectIndex As TAB_FORM)
On Error GoTo ErrHandle

   Dim i As Integer

   For i = 0 To tabMenu.MenuCount - 1
      blnVisFrame(i) = False
   Next

   blnVisFrame(selectIndex) = True

   fraOrder.Visible = blnVisFrame(TAB_FORM.COL_ORDER)
   fraConsign.Visible = blnVisFrame(TAB_FORM.COL_CONSIGN)
   fraContract.Visible = blnVisFrame(TAB_FORM.COL_CONTRACT)

   tabMenu.Selected(CInt(selectIndex)) = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFrameSelect")
   Err.Raise gErrhandler.LastErrNo, "SetFrameSelect", gErrhandler.LastErrMsg
End Sub

Private Sub SetServiceCode()
On Error GoTo ErrHandle

   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   cmdPrint.tag = SERVICE_CODE_PRINT
   cmdApprove.tag = "ACCEPT"
   cmdCancelApprove.tag = "UNACCEPT"
   cmdDebitReq.tag = "SEND"
   cmdCancelDebitReq.tag = "CANCEL_SEND"
   cmdFine.tag = "FINE_DETAIL"
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableServiceCode()
On Error GoTo ErrHandle
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   cmdAdd.Enabled = IIf(cmdAdd.Enabled, cBoolTag(cmdAdd.tag), False)
   cmdEdit.Enabled = IIf(cmdEdit.Enabled, cBoolTag(cmdEdit.tag), False)
   cmdDelete.Enabled = IIf(cmdDelete.Enabled, cBoolTag(cmdDelete.tag), False)
   cmdSearch.Enabled = IIf(cmdSearch.Enabled, cBoolTag(cmdSearch.tag), False)
   cmdPrint.Enabled = IIf(cmdPrint.Enabled, cBoolTag(cmdPrint.tag), False)
   cmdFine.Enabled = IIf(cmdFine.Enabled, cBoolTag(cmdFine.tag), False)
   
   cmdF1281.Enabled = IIf(cmdF1281.Enabled, cBoolTag(cmdSearch.tag), False)
   
   cmdApprove.Enabled = IIf(cmdApprove.Enabled, cBoolTag(cmdApprove.tag), False)
   cmdCancelApprove.Enabled = IIf(cmdCancelApprove.Enabled, cBoolTag(cmdCancelApprove.tag), False)
   
   If Not mLock Is Nothing Then mLock.LockUI
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetEnableServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetEnableServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetRefDocPayType()
On Error GoTo ErrHandle
   
   Dim blnF109 As Boolean
   Dim blnF128 As Boolean
   Dim blnPayFull As Boolean
   Dim blnPayPeriod As Boolean
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         blnF109 = True
      
      Case REF_TYPE_F128
         blnF128 = True
   End Select
   
   Select Case f1281_data.GET_PAY_TYPE
      Case E11_PAY_TYPE_FULL
         blnPayFull = True
      
      Case E11_PAY_TYPE_PERIOD
         blnPayPeriod = True
   End Select
   
   lblPeriod.Visible = blnF109 And Not blnPayFull
   txtPeriod.Visible = blnF109 And Not blnPayFull
   
   cmdAddDetail.Visible = Not blnPayFull
   cmdEditDetail.Visible = Not blnPayFull
   cmdDeleteDetail.Visible = Not blnPayFull
   
   lblQuantity.ForeColor = IIf(Not blnPayFull, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   txtQuantity.Enabled = Not blnPayFull
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetRefDocPayType")
   Err.Raise gErrhandler.LastErrNo, "SetRefDocPayType", gErrhandler.LastErrMsg
End Sub

Private Sub SetRefDocOption()
On Error GoTo ErrHandle
   
   Dim blnF109 As Boolean
   Dim blnF128 As Boolean
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         blnF109 = True
         lblRefDoc.Caption = LABEL_REF_F109
         Call SetTextBoxProperty(txtRefDoc, 20, eNormal, vbLeftJustify)
      
      Case REF_TYPE_F128
         blnF128 = True
         lblRefDoc.Caption = LABEL_REF_F128
         Call SetTextBoxProperty(txtRefDoc, 40, eNormal, vbLeftJustify)
   End Select
   
   lblInsurPer.Visible = blnF109
   txtInsurPer.Visible = blnF109
   lblTotalInsurAmt.Visible = blnF109
   txtTotalInsurAmt.Visible = blnF109
   
   Call SetRefDocPayType
   Call HaveData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetRefDocOption")
   Err.Raise gErrhandler.LastErrNo, "SetRefDocOption", gErrhandler.LastErrMsg
End Sub

Private Sub SetEditFlag()
On Error GoTo ErrHandle
   
   Dim blnEditFlag As Boolean
   
   If f1281_data.GET_EDIT_FLAG = FLAG_Y Then
      blnEditFlag = True
   End If
   
   txtQuantity.Locked = IIf(txtQuantity.Locked, True, Not blnEditFlag)
   cmdEditDetail.Enabled = IIf(mCArray.ItemCount > 0, blnEditFlag, False)
   
   If cmdAddDetail.Visible Then cmdAddDetail.Enabled = IIf(mCArray.ItemCount > 0, blnEditFlag, False)
   If cmdDeleteDetail.Visible Then cmdDeleteDetail.Enabled = IIf(mCArray.ItemCount > 0, blnEditFlag, False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEditFlag")
   Err.Raise gErrhandler.LastErrNo, "SetEditFlag", gErrhandler.LastErrMsg
End Sub

Private Sub SetDocStatus()
On Error GoTo ErrHandle
   
   Dim blnReady As Boolean
   Dim blnAccept As Boolean
   Dim blnDocStatusY As Boolean
   Dim blnNoStatus As Boolean
   
   If FormMode = Ready Then blnReady = True
   If FormMode = accept Then blnAccept = True
   
   If f1281_data.GET_DOC_STATUS = "" Then
      blnNoStatus = True
   ElseIf f1281_data.GET_DOC_STATUS = FLAG_Y Then
      blnDocStatusY = True
   End If
   
   cmdEdit.Enabled = Not blnDocStatusY And blnReady
   cmdDelete.Enabled = Not blnDocStatusY And blnReady
   
   cmdApprove.Enabled = Not blnDocStatusY And Not blnNoStatus And blnReady
                        
   cmdCancelApprove.Enabled = blnDocStatusY And Not blnNoStatus And blnReady
   
   cmdApprove.Visible = Not blnDocStatusY And Not blnNoStatus And (blnReady Or blnAccept)
   cmdCancelApprove.Visible = blnDocStatusY And Not blnNoStatus And blnReady
   
   lblStatus.Caption = IIf(blnNoStatus, "", LABEL_DOC_STATUS & _
                       IIf(blnDocStatusY, LABEL_DOC_STATUS_Y, LABEL_DOC_STATUS_N))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "SetDocStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetDebitStatus()
On Error GoTo ErrHandle
   
   Dim blnReady As Boolean
   Dim blnDocStatusY As Boolean
   Dim blnDebitStatusClose As Boolean
   Dim blnDebitStatusReq As Boolean
   Dim blnNoStatus As Boolean
   
   If FormMode = Ready Then blnReady = True
   
   If f1281_data.GET_DOC_STATUS = gSTATUS_OK Then blnDocStatusY = True
   
   If f1281_data.GET_DEBIT_STATUS = "" Then
      blnNoStatus = True
   ElseIf f1281_data.GET_DEBIT_STATUS = DEBIT_STATUS_YES Then
      blnDebitStatusReq = True
   ElseIf f1281_data.GET_DEBIT_STATUS = DEBIT_STATUS_CLOSE Then
      blnDebitStatusClose = True
   End If
   
   cmdCancelDebitReq.Enabled = Not blnDebitStatusClose And cBoolTag(cmdCancelDebitReq.tag)
   cmdCancelDebitReq.Visible = (blnDebitStatusReq Or blnDebitStatusClose) And blnReady
   cmdDebitReq.Enabled = blnDocStatusY And cBoolTag(cmdDebitReq.tag)
   cmdDebitReq.Visible = Not blnDebitStatusReq And _
                         Not blnDebitStatusClose And _
                         Not blnNoStatus And blnReady
                         
   cmdCancelApprove.Enabled = Not blnDebitStatusReq And _
                              Not blnDebitStatusClose And _
                              blnReady And cBoolTag(cmdCancelApprove.tag)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDebitStatus")
   Err.Raise gErrhandler.LastErrNo, "SetDebitStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetLabelUnitName()
On Error GoTo ErrHandle
   
   Dim lblUnitName As String
   
   If mCArray.ItemCount > 0 And grdData.row > 0 Then
      lblUnitName = mCArray.data(grdData.row, GRID_DATA.COL_UNIT_NAME)
   End If

   'lblRemainQuantityBath.Caption = lblUnitName
   'lblQuantityBath.Caption = lblUnitName
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLabelUnitName")
   Err.Raise gErrhandler.LastErrNo, "SetLabelUnitName", gErrhandler.LastErrMsg
End Sub

Private Sub SetLabelConsignee()
On Error GoTo ErrHandle
   
   Dim blnAccept As Boolean
   Dim colorLblCons As String
   
   If FormMode = accept Then
      blnAccept = True
   End If
   
   colorLblCons = IIf(blnAccept, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   
   If lblConsigneeName.ForeColor = colorLblCons Then GoTo BEFORE_EXIT
   
   lblConsigneeName.ForeColor = colorLblCons
   lblConsigneePos.ForeColor = colorLblCons
   lblConsigneeDate.ForeColor = colorLblCons
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLabelConsignee")
   Err.Raise gErrhandler.LastErrNo, "SetLabelConsignee", gErrhandler.LastErrMsg
End Sub

Private Sub SetLabelMofDoc()
On Error GoTo ErrHandle
   
   Dim blnHaveData As Boolean
   Dim colorLblMof As String
   
   If txtMofDocNo.Text <> "" Or _
      mskMofDocDate.Text <> gConstMskDate Or _
      txtRemark.Text <> "" Then
      blnHaveData = True
   End If
   
   colorLblMof = IIf(blnHaveData, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
   
   If lblMofDocNo.ForeColor = colorLblMof Then GoTo BEFORE_EXIT
   
   lblMofDocNo.ForeColor = colorLblMof
   lblMofDocDate.ForeColor = colorLblMof
   'lblRemark.ForeColor = colorLblMof
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLabelMofDoc")
   Err.Raise gErrhandler.LastErrNo, "SetLabelMofDoc", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateTotal()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim totQuantity As Double
   Dim totQuantityAmt As Double
   Dim totInsurAmt As Double
   Dim totPayAmt As Double
   Dim totVatAmt As Double
   
   Dim blnHaveData As Boolean
   
   If mCArray.ItemCount > 0 Then blnHaveData = True
   
   For i = 1 To mCArray.ItemCount
      totQuantity = totQuantity + val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY)))
      totQuantityAmt = totQuantityAmt + val(UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOT_REMAIN)))
   Next
   
   totInsurAmt = Round(totQuantityAmt * (val(f1281_data.GET_INSUR_PERCENT) / 100), 2)
   
   totPayAmt = totQuantityAmt - totInsurAmt
   
   Select Case f1281_data.GET_VAT_TYPE
      Case gVatType.IncVat
         totVatAmt = Round(totQuantityAmt * (val(f1281_data.GET_VAT_RATE) / (100 + val(f1281_data.GET_VAT_RATE))), 2)
      
      Case gVatType.ExcVat
         totVatAmt = Round(totQuantityAmt * (val(f1281_data.GET_VAT_RATE) / 100), 2)
         totPayAmt = totPayAmt + totVatAmt
         
      Case gVatType.NoVat
         totVatAmt = 0
   End Select
   
   f1281_data.SET_TOTAL_QUANTITY = IIf(blnHaveData, totQuantity, "")
   f1281_data.SET_TOTAL_QUANTITY_AMT = IIf(blnHaveData, totQuantityAmt, "")
   f1281_data.SET_TOTAL_INSUR_AMT = IIf(blnHaveData, totInsurAmt, "")
   f1281_data.SET_TOTAL_PAY_AMT = IIf(blnHaveData, totPayAmt, "")
   f1281_data.SET_TOTAL_VAT_AMT = IIf(blnHaveData, totVatAmt, "")
   
   Call SetUI(TOTAL_AMOUNT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotal")
   Err.Raise gErrhandler.LastErrNo, "CalculateTotal", gErrhandler.LastErrMsg
End Sub

Private Sub ModifyGridData(ByVal rowSelect As Integer)
On Error GoTo ErrHandle

   If rowSelect = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   If txtTotalPrice.Text = "" Then
      txtTotalPrice.Text = Format_Number(val(UnFormat_Number(txtRefPrice.Text)) * _
                           val(UnFormat_Number(txtQuantity.Text)), , , True)
   End If
   
   f1281_data.GET_F1281_ARRAY_D.data(rowSelect, GET_F1281.COL_QUANTITY) = UnFormat_Number(txtQuantity.Text)
   f1281_data.GET_F1281_ARRAY_D.data(rowSelect, GET_F1281.COL_TOT_REMAIN) = UnFormat_Number(txtTotalPrice.Text)
   
   mCArray(rowSelect, GRID_DATA.COL_QUANTITY) = txtQuantity.Text
   mCArray(rowSelect, GRID_DATA.COL_TOT_REMAIN) = txtTotalPrice.Text

   Call mCGridEx.RefreshRowIndex(rowSelect)
   
   Call SetUI(GRID_SELECT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyGridData")
   Err.Raise gErrhandler.LastErrNo, "ModifyGridData", gErrhandler.LastErrMsg
End Sub

Private Sub ModifyF128PayFull()
On Error GoTo ErrHandle
   
   Dim i As Integer

   For i = 1 To f1281_data.GET_F1281_ARRAY_D.ItemCount
      f1281_data.GET_F1281_ARRAY_D.data(i, GET_F1281.COL_QUANTITY) = _
      f1281_data.GET_F1281_ARRAY_D.data(i, GET_F1281.COL_REMAIN_QTY)
      
      f1281_data.GET_F1281_ARRAY_D.data(i, GET_F1281.COL_TOT_REMAIN) = _
      CStr(val(f1281_data.GET_F1281_ARRAY_D.data(i, GET_F1281.COL_REMAIN_QTY)) * _
      f1281_data.GET_F1281_ARRAY_D.data(i, GET_F1281.COL_REF_PRICE))
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyF128PayFull")
   Err.Raise gErrhandler.LastErrNo, "ModifyF128PayFull", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal clearType As TYPE_UI = TYPE_UI.ALL, Optional ByVal byRecursive As Boolean = False)
On Error GoTo ErrHandle
   
   Select Case clearType
      Case TYPE_UI.ALL
         f1281_data.SET_F1281_NO = ""
         Call ClearUI(F1281_NO_DOC, True)
         Call SetUI
         
      Case TYPE_UI.F1281_NO_DOC
         f1281_data.SET_REF_TYPE = REF_TYPE_F109
         f1281_data.SET_F1281_ID = ""
         f1281_data.SET_F1281_DATE = ""
         f1281_data.SET_EXPIRE_DATE = ""
         f1281_data.SET_TYPE_DESC = ""
         
         f1281_data.SET_MOF_DOC_NO = ""
         f1281_data.SET_MOF_DOC_DATE = ""
         f1281_data.SET_REMARK = ""
         
         f1281_data.SET_BUDGET_YEAR = ""
         f1281_data.SET_PLAN_NAME = ""
         f1281_data.SET_AMOUNT = ""
         f1281_data.SET_GF_NO = ""
         f1281_data.SET_GF_DATE = ""
         f1281_data.SET_PO_NO = ""
         f1281_data.SET_BUDGET_NAME = ""
         f1281_data.SET_BUDGET_CODE = ""
         f1281_data.SET_FUND_RESERVE_NO = ""
      
         f1281_data.SET_DOC_STATUS = ""
         f1281_data.SET_DEBIT_STATUS = ""
         
         f1281_data.SET_CREATE_USER = ""
         f1281_data.SET_CREATE_DATETIME = ""
         f1281_data.SET_UPDATE_USER = ""
         f1281_data.SET_UPDATE_DATETIME = ""
         
         Call ClearUI(REF, True)
         Call ClearUI(CONSIGN, True)
         
         If Not byRecursive Then
            Call SetUI(F1281_NO_DOC)
         End If
         
      Case TYPE_UI.REF
         f1281_data.SET_F109_NO = ""
         f1281_data.SET_F128_NO = ""
         
         Call ClearUI(REF_NO_DOC, True)

         If Not byRecursive Then
            Call SetUI(REF)
         End If
      
      Case TYPE_UI.REF_NO_DOC
         f1281_data.SET_REC_DEL_COUNT = 0
         f1281_data.SET_REF_DEL_ID = ""
         f1281_data.SET_REC_SEQ_NO = ""
         f1281_data.SET_PAY_TYPE = ""
         f1281_data.SET_FINE_FLAG = FLAG_N
         f1281_data.SET_F109_ID = ""
         f1281_data.SET_F109_D_ID = ""
         f1281_data.SET_F128_ID = ""
         f1281_data.SET_F128_D_ID = ""
         f1281_data.SET_F109_DATE = ""
         f1281_data.SET_F128_DATE = ""
      
         f1281_data.SET_F101_NO = ""
         f1281_data.SET_F101_DATE = ""
         f1281_data.SET_CONSIGN_LOC = ""
         
         f1281_data.SET_F109_PERIOD_ID = ""
         f1281_data.SET_PERIOD_NO = ""
         f1281_data.SET_INSUR_PERCENT = ""
         
         f1281_data.SET_COMMITTEE1_NAME = ""
         f1281_data.SET_COMMITTEE2_NAME = ""
         f1281_data.SET_COMMITTEE3_NAME = ""
         f1281_data.SET_COMMITTEE4_NAME = ""
         f1281_data.SET_COMMITTEE5_NAME = ""
         f1281_data.SET_COMMITTEE1_POS = ""
         f1281_data.SET_COMMITTEE2_POS = ""
         f1281_data.SET_COMMITTEE3_POS = ""
         f1281_data.SET_COMMITTEE4_POS = ""
         f1281_data.SET_COMMITTEE5_POS = ""
         f1281_data.SET_COMMITTEE1_RES = ""
         f1281_data.SET_COMMITTEE2_RES = ""
         f1281_data.SET_COMMITTEE3_RES = ""
         f1281_data.SET_COMMITTEE4_RES = ""
         f1281_data.SET_COMMITTEE5_RES = ""
         
         f1281_data.SET_PLAN_CODE = ""
         f1281_data.SET_FUND_CODE = ""
         f1281_data.SET_MONEY_CODE = ""
         f1281_data.SET_ACT_NAME = ""
         f1281_data.SET_ACT_CODE = ""
         
         Call ClearUI(TOTAL_AMOUNT, True)
         Call ClearUI(GRID_ORDER, True)
         Call ClearUI(CONSIGN_FINE, True)
         
         If Not byRecursive Then
            Call SetUI(REF_NO_DOC)
         End If
         
      Case TYPE_UI.TOTAL_AMOUNT
         f1281_data.SET_TOTAL_QUANTITY = ""
         f1281_data.SET_TOTAL_QUANTITY_AMT = ""
         f1281_data.SET_TOTAL_INSUR_AMT = ""
         f1281_data.SET_TOTAL_PAY_AMT = ""
         f1281_data.SET_TOTAL_VAT_AMT = ""
         
         If Not byRecursive Then
            Call SetUI(TOTAL_AMOUNT)
         End If
         
      Case TYPE_UI.GRID_ORDER
         f1281_data.GET_F1281_ARRAY_D.Clear
         
         Call ClearUI(GRID_SELECT)
         
         If Not byRecursive Then
            Call SetUI(GRID_SELECT)
         End If
         
      Case TYPE_UI.GRID_SELECT
         txtOrderDetail.Text = ""
         txtRefQuantity.Text = ""
         txtUnitName.Text = ""
         txtRemainQuantity.Text = ""
         txtRefPrice.Text = ""
         txtQuantity.Text = ""
         txtTotalRefPrice.Text = ""
         txtTotalPrice.Text = ""
         
      Case TYPE_UI.CONSIGN
         f1281_data.SET_CONSIGNEE_NAME = ""
         f1281_data.SET_CONSIGNEE_DATE = ""
         
         Call ClearUI(CONSIGN_POS, True)
         
         If Not byRecursive Then
            Call SetUI(CONSIGN)
         End If
      
      Case TYPE_UI.CONSIGN_POS
         f1281_data.SET_CONSIGNEE_POS = ""
         
         If Not byRecursive Then
            Call SetUI(CONSIGN_POS)
         End If
         
      Case TYPE_UI.CONSIGN_FINE
         f1281_data.SET_TOTAL_FINE_AMT = ""
         f1281_data.SET_FINE_AMOUNT = ""
         f1281_data.SET_FINE_REMARK = ""
         
         If Not byRecursive Then
            Call SetUI(CONSIGN_FINE)
         End If
   End Select
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI(Optional ByVal setType As TYPE_UI = TYPE_UI.ALL)
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim pdata() As String
   Dim tmpData() As String
   Dim blnNoData As Boolean
   
   Select Case setType
      Case TYPE_UI.ALL
         txtF1281.Text = f1281_data.GET_F1281_NO
         Call SetUI(F1281_NO_DOC)
         
      Case TYPE_UI.F1281_NO_DOC
         mskF1281Date.Text = ThaiDate(f1281_data.GET_F1281_DATE, , True)
         mskExpireDate.Text = ThaiDate(f1281_data.GET_EXPIRE_DATE, , True)
         txtTypeDesc.Text = f1281_data.GET_TYPE_DESC
         
         txtMofDocNo.Text = f1281_data.GET_MOF_DOC_NO
         mskMofDocDate.Text = ThaiDate(f1281_data.GET_MOF_DOC_DATE, , True)
         txtRemark.Text = f1281_data.GET_REMARK
         
         txtBudgetYear.Text = f1281_data.GET_BUDGET_YEAR
         txtPlanName.Text = f1281_data.GET_PLAN_NAME
         txtAmount.Text = Format_Number(f1281_data.GET_AMOUNT, , , True)
         txtGFNo.Text = f1281_data.GET_GF_NO
         mskGFDate.Text = ThaiDate(f1281_data.GET_GF_DATE, , True)
         txtPONo.Text = f1281_data.GET_PO_NO
         txtBudgetName.Text = f1281_data.GET_BUDGET_NAME
         txtBudgetCode.Text = f1281_data.GET_BUDGET_CODE
         txtFundReserveNo.Text = f1281_data.GET_FUND_RESERVE_NO
         
         txtCreateUser.Text = f1281_data.GET_CREATE_USER
         txtCreateDatetime.Text = ThaiDate(f1281_data.GET_CREATE_DATETIME)
         txtUpdateUser.Text = f1281_data.GET_UPDATE_USER
         txtUpdateDatetime.Text = ThaiDate(f1281_data.GET_UPDATE_DATETIME)
         
         Call SetUI(REF)
         Call SetUI(CONSIGN)
         
      Case TYPE_UI.REF
         Select Case f1281_data.GET_REF_TYPE
            Case REF_TYPE_F109
               optF109.value = True
               optF128.value = False
               txtRefDoc.Text = f1281_data.GET_F109_NO
               
            Case REF_TYPE_F128
               optF109.value = False
               optF128.value = True
               txtRefDoc.Text = f1281_data.GET_F128_NO
         End Select
         
         Call SetUI(REF_NO_DOC)
      
      Case TYPE_UI.REF_NO_DOC
         txtRecSeqNo.Text = f1281_data.GET_REC_SEQ_NO
      
         Select Case f1281_data.GET_REF_TYPE
            Case REF_TYPE_F109
               txtRefDocDate.Text = ThaiDate(f1281_data.GET_F109_DATE)
               
            Case REF_TYPE_F128
               txtRefDocDate.Text = ThaiDate(f1281_data.GET_F128_DATE)
         End Select

         txtF101.Text = f1281_data.GET_F101_NO
         txtF101Date.Text = ThaiDate(f1281_data.GET_F101_DATE)
         txtConLoc.Text = f1281_data.GET_CONSIGN_LOC
         
         txtPeriod.Text = f1281_data.GET_PERIOD_NO
         txtInsurPer.Text = f1281_data.GET_INSUR_PERCENT
         
         txtCommitteeName1.Text = f1281_data.GET_COMMITTEE1_NAME
         txtCommitteeName2.Text = f1281_data.GET_COMMITTEE2_NAME
         txtCommitteeName3.Text = f1281_data.GET_COMMITTEE3_NAME
         txtCommitteeName4.Text = f1281_data.GET_COMMITTEE4_NAME
         txtCommitteeName5.Text = f1281_data.GET_COMMITTEE5_NAME
         txtCommitteePos1.Text = f1281_data.GET_COMMITTEE1_POS
         txtCommitteePos2.Text = f1281_data.GET_COMMITTEE2_POS
         txtCommitteePos3.Text = f1281_data.GET_COMMITTEE3_POS
         txtCommitteePos4.Text = f1281_data.GET_COMMITTEE4_POS
         txtCommitteePos5.Text = f1281_data.GET_COMMITTEE5_POS
         txtCommitteeRes1.Text = GetExamineRes(f1281_data.GET_COMMITTEE1_RES)
         txtCommitteeRes2.Text = GetExamineRes(f1281_data.GET_COMMITTEE2_RES)
         txtCommitteeRes3.Text = GetExamineRes(f1281_data.GET_COMMITTEE3_RES)
         txtCommitteeRes4.Text = GetExamineRes(f1281_data.GET_COMMITTEE4_RES)
         txtCommitteeRes5.Text = GetExamineRes(f1281_data.GET_COMMITTEE5_RES)

         txtPlanCode.Text = f1281_data.GET_PLAN_CODE
         txtFundCode.Text = f1281_data.GET_FUND_CODE
         txtMoneyCode.Text = f1281_data.GET_MONEY_CODE
         txtActName.Text = f1281_data.GET_ACT_NAME
         txtActCode.Text = f1281_data.GET_ACT_CODE
         
         Call SetUI(TOTAL_AMOUNT)
         Call SetUI(GRID_ORDER)
         Call SetUI(CONSIGN_FINE)
         
      Case TYPE_UI.TOTAL_AMOUNT
         txtTotalQuantity.Text = Format_Number(f1281_data.GET_TOTAL_QUANTITY, 0, , True)
         txtTotalQuantityAll.Text = Format_Number(f1281_data.GET_TOTAL_QUANTITY_AMT, , , True)
         txtTotalInsurAmt.Text = Format_Number(f1281_data.GET_TOTAL_INSUR_AMT, , , True)
         txtTotalPayAmt.Text = Format_Number(f1281_data.GET_TOTAL_PAY_AMT, , , True)
         txtVat.Text = Format_Number(f1281_data.GET_TOTAL_VAT_AMT, , , True)
         
      Case TYPE_UI.GRID_ORDER
         ReDim pdata(GRID_DATA.COL_COUNT) As String
         
         mCArray.Clear
         
         For i = 1 To f1281_data.GET_F1281_ARRAY_D.ItemCount
            If Not f1281_data.GetRowDataDetail(tmpData, i) Then GoTo BEFORE_EXIT
            pdata(GRID_DATA.COL_ORDER_DETAIL) = tmpData(GET_F1281.COL_ORDER_DETAIL)
            pdata(GRID_DATA.COL_REF_QUANTITY) = Format_Number(tmpData(GET_F1281.COL_REF_QUANTITY), 0, , True)
            pdata(GRID_DATA.COL_UNIT_NAME) = tmpData(GET_F1281.COL_UNIT_NAME)
            pdata(GRID_DATA.COL_REF_PRICE) = Format_Number(tmpData(GET_F1281.COL_REF_PRICE), , , True)
            pdata(GRID_DATA.COL_REMAIN_QTY) = Format_Number(tmpData(GET_F1281.COL_REMAIN_QTY), 0, , True)
            pdata(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(GET_F1281.COL_QUANTITY), 0, , True)
            pdata(GRID_DATA.COL_TOT_REMAIN) = Format_Number(tmpData(GET_F1281.COL_TOT_REMAIN), , , True)
            pdata(GRID_DATA.COL_F1281_D_ID) = tmpData(GET_F1281.COL_F1281_D_ID)
            pdata(GRID_DATA.COL_F109_D_ID) = tmpData(GET_F1281.COL_F109_D_ID)
            pdata(GRID_DATA.COL_F128_D_ID) = tmpData(GET_F1281.COL_F128_D_ID)
            pdata(GRID_DATA.COL_UNIT_ID) = tmpData(GET_F1281.COL_UNIT_ID)
            pdata(GRID_DATA.COL_TOTAL_PRICE) = Format_Number(tmpData(GET_F1281.COL_TOTAL_PRICE), , , True)
            
            If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
         Next
         
'         Select Case f1281_data.GET_SVC_TYPE
'            Case GET_TYPE
'               For i = 1 To f1281_data.GET_F1281_ARRAY_D.ItemCount
'                  If Not f1281_data.GetRowDataDetail(tmpData, i) Then GoTo BEFORE_EXIT
'                  pData(GRID_DATA.COL_ORDER_DETAIL) = tmpData(GET_F1281.COL_ORDER_DETAIL)
'                  pData(GRID_DATA.COL_REF_QUANTITY) = Format_Number(tmpData(GET_F1281.COL_REF_QUANTITY), 0, , True)
'                  pData(GRID_DATA.COL_UNIT_NAME) = tmpData(GET_F1281.COL_UNIT_NAME)
'                  pData(GRID_DATA.COL_REF_PRICE) = Format_Number(tmpData(GET_F1281.COL_REF_PRICE), , , True)
'                  pData(GRID_DATA.COL_REMAIN_QTY) = Format_Number(tmpData(GET_F1281.COL_REMAIN_QTY), 0, , True)
'                  pData(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(GET_F1281.COL_QUANTITY), 0, , True)
'                  pData(GRID_DATA.COL_TOT_REMAIN) = Format_Number(tmpData(GET_F1281.COL_TOT_REMAIN), , , True)
'                  pData(GRID_DATA.COL_F1281_D_ID) = tmpData(GET_F1281.COL_F1281_D_ID)
'                  pData(GRID_DATA.COL_F109_D_ID) = tmpData(GET_F1281.COL_F109_D_ID)
'                  pData(GRID_DATA.COL_F128_D_ID) = tmpData(GET_F1281.COL_F128_D_ID)
'                  pData(GRID_DATA.COL_UNIT_ID) = tmpData(GET_F1281.COL_UNIT_ID)
'                  pData(GRID_DATA.COL_TOTAL_PRICE) = Format_Number(tmpData(GET_F1281.COL_TOTAL_PRICE), , , True)
'
'                  If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT
'               Next
'
'            Case REF_TYPE
'               For i = 1 To f1281_data.GET_F1281_ARRAY_D.ItemCount
'                  If Not f1281_data.GetRowDataDetail(tmpData, i) Then GoTo BEFORE_EXIT
'
'                  pData(GRID_DATA.COL_ORDER_DETAIL) = tmpData(LST_REF_DETAIL.COL_ORDER_DETAIL)
'                  pData(GRID_DATA.COL_REF_QUANTITY) = Format_Number(tmpData(LST_REF_DETAIL.COL_REF_QUANTITY), 0, , True)
'                  pData(GRID_DATA.COL_UNIT_NAME) = tmpData(LST_REF_DETAIL.COL_UNIT_NAME)
'                  pData(GRID_DATA.COL_REF_PRICE) = Format_Number(tmpData(LST_REF_DETAIL.COL_REF_PRICE), , , True)
'                  pData(GRID_DATA.COL_REMAIN_QTY) = Format_Number(tmpData(LST_REF_DETAIL.COL_REMAIN_QTY), 0, , True)
'                  pData(GRID_DATA.COL_QUANTITY) = Format_Number(tmpData(LST_REF_DETAIL.COL_QUANTITY), 0, , True)
'                  pData(GRID_DATA.COL_TOT_REMAIN) = Format_Number(tmpData(LST_REF_DETAIL.COL_TOT_REMAIN), , , True)
'                  pData(GRID_DATA.COL_UNIT_ID) = tmpData(LST_REF_DETAIL.COL_UNIT_ID)
'                  pData(GRID_DATA.COL_TOTAL_PRICE) = Format_Number(tmpData(LST_REF_DETAIL.COL_TOTAL_PRICE), , , True)
'
'                  pData(GRID_DATA.COL_F1281_D_ID) = ""
'                  pData(GRID_DATA.COL_F109_D_ID) = tmpData(LST_REF_DETAIL.COL_F109_D_ID)
'                  pData(GRID_DATA.COL_F128_D_ID) = tmpData(LST_REF_DETAIL.COL_F128_D_ID)
'
'                  If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT
'               Next
'         End Select
         
         mCGridEx.Rebind
         
         Call SetUI(GRID_SELECT)
         
      Case TYPE_UI.GRID_SELECT
         If grdData.row < 1 Or _
            grdData.row > mCArray.ItemCount Or _
            mCArray.ItemCount = 0 Then
            blnNoData = True
         End If
      
         txtOrderDetail.Text = IIf(blnNoData, "", mCArray.data(grdData.row, GRID_DATA.COL_ORDER_DETAIL))
         txtRefQuantity.Text = IIf(blnNoData, "", mCArray.data(grdData.row, GRID_DATA.COL_REF_QUANTITY))
         txtUnitName.Text = IIf(blnNoData, "", mCArray.data(grdData.row, GRID_DATA.COL_UNIT_NAME))
         txtRemainQuantity.Text = IIf(blnNoData, "", mCArray.data(grdData.row, GRID_DATA.COL_REMAIN_QTY))
         txtRefPrice.Text = IIf(blnNoData, "", mCArray.data(grdData.row, GRID_DATA.COL_REF_PRICE))
         txtQuantity.Text = IIf(blnNoData, "", mCArray.data(grdData.row, GRID_DATA.COL_QUANTITY))
         txtTotalRefPrice.Text = IIf(blnNoData, "", mCArray.data(grdData.row, GRID_DATA.COL_TOTAL_PRICE))
         txtTotalPrice.Text = IIf(blnNoData, "", mCArray.data(grdData.row, GRID_DATA.COL_TOT_REMAIN))

      Case TYPE_UI.CONSIGN
         cboConsigneeName.Text = f1281_data.GET_CONSIGNEE_NAME
         mskConsigneeDate.Text = ThaiDate(f1281_data.GET_CONSIGNEE_DATE, , True)
            
         Call SetUI(CONSIGN_POS)
         
      Case TYPE_UI.CONSIGN_POS
         txtConsigneePos.Text = f1281_data.GET_CONSIGNEE_POS
         
      Case TYPE_UI.CONSIGN_FINE
         txtFineAmount.Text = Format_Number(f1281_data.GET_FINE_AMOUNT, , , True)
         txtFineRemark.Text = f1281_data.GET_FINE_REMARK
   End Select
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle

   If f1281_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim pdata() As String
   
   f1281_data.SET_F1281_NO = txtF1281.Text
   f1281_data.SET_F1281_DATE = DateDMY2YMD(mskF1281Date.Text)
   f1281_data.SET_EXPIRE_DATE = DateDMY2YMD(mskExpireDate.Text)

   f1281_data.SET_TOTAL_INSUR_AMT = UnFormat_Number(txtTotalInsurAmt.Text)
   f1281_data.SET_TOTAL_FINE_AMT = UnFormat_Number(txtFineAmount.Text)
   f1281_data.SET_TOTAL_PAY_AMT = UnFormat_Number(txtTotalPayAmt.Text)

   f1281_data.SET_CONSIGNEE_NAME = cboConsigneeName.Text
   f1281_data.SET_CONSIGNEE_POS = txtConsigneePos.Text
   f1281_data.SET_CONSIGNEE_DATE = DateDMY2YMD(mskConsigneeDate.Text)
   f1281_data.SET_TYPE_DESC = txtTypeDesc.Text
   
   f1281_data.SET_BUDGET_YEAR = txtBudgetYear.Text
   f1281_data.SET_PLAN_CODE = txtPlanCode.Text
   f1281_data.SET_PLAN_NAME = txtPlanName.Text
   f1281_data.SET_FUND_CODE = txtFundCode.Text
   f1281_data.SET_MONEY_CODE = txtMoneyCode.Text
   f1281_data.SET_ACT_CODE = txtActCode.Text
   f1281_data.SET_ACT_NAME = txtActName.Text
   f1281_data.SET_BUDGET_CODE = txtBudgetCode.Text
   f1281_data.SET_BUDGET_NAME = txtBudgetName.Text
   f1281_data.SET_FUND_RESERVE_NO = txtFundReserveNo.Text
   f1281_data.SET_AMOUNT = UnFormat_Number(txtAmount.Text)
   f1281_data.SET_GF_NO = txtGFNo.Text
   f1281_data.SET_GF_DATE = DateDMY2YMD(mskGFDate.Text)
   f1281_data.SET_PO_NO = txtPONo.Text
   f1281_data.SET_REMARK = txtRemark.Text

   f1281_data.SET_MOF_DOC_DATE = DateDMY2YMD(mskMofDocDate.Text)
   f1281_data.SET_MOF_DOC_NO = txtMofDocNo.Text
   
   f1281_data.SET_REC_COUNT = mCArray.ItemCount
   
   ReDim pdata(GRID_DATA.COL_COUNT) As String
   
   For i = 1 To mCArray.ItemCount
      pdata(GRID_DATA.COL_F109_D_ID) = pdata(GRID_DATA.COL_F109_D_ID) & _
                                       mCArray.data(i, GRID_DATA.COL_F109_D_ID) & "|"
                                       
      pdata(GRID_DATA.COL_F128_D_ID) = pdata(GRID_DATA.COL_F128_D_ID) & _
                                       mCArray.data(i, GRID_DATA.COL_F128_D_ID) & "|"
                                       
      pdata(GRID_DATA.COL_QUANTITY) = pdata(GRID_DATA.COL_QUANTITY) & _
                                       UnFormat_Number(mCArray.data(i, GRID_DATA.COL_QUANTITY), 0) & "|"
   
      pdata(GRID_DATA.COL_UNIT_ID) = pdata(GRID_DATA.COL_UNIT_ID) & _
                                     mCArray.data(i, GRID_DATA.COL_UNIT_ID) & "|"
      
      pdata(GRID_DATA.COL_UNIT_NAME) = pdata(GRID_DATA.COL_UNIT_NAME) & _
                                     mCArray.data(i, GRID_DATA.COL_UNIT_NAME) & "|"
      
      pdata(GRID_DATA.COL_TOTAL_PRICE) = pdata(GRID_DATA.COL_TOTAL_PRICE) & _
                                       UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOTAL_PRICE)) & "|"
   Next
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         f1281_data.SET_F109_D_ID = pdata(GRID_DATA.COL_F109_D_ID)
      
      Case REF_TYPE_F128
         f1281_data.SET_F128_D_ID = pdata(GRID_DATA.COL_F128_D_ID)
   End Select
   
   f1281_data.SET_QUANTITY = pdata(GRID_DATA.COL_QUANTITY)
   f1281_data.SET_UNIT_ID = pdata(GRID_DATA.COL_UNIT_ID)
   f1281_data.SET_UNIT_NAME = pdata(GRID_DATA.COL_UNIT_NAME)
   f1281_data.SET_TOTAL_PRICE = pdata(GRID_DATA.COL_TOTAL_PRICE)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub HaveData()
On Error GoTo ErrHandle
   
   Dim blnHaveRef As Boolean
   Dim blnHaveData As Boolean

   If mCArray.ItemCount > 0 Then blnHaveData = True
   If f1281_data.GET_F109_ID <> "" Or f1281_data.GET_F128_ID <> "" Then blnHaveRef = True
   
   grdData.Enabled = blnHaveData
   txtQuantity.Locked = Not blnHaveData
   
   cmdAddDetail.Enabled = blnHaveRef
   cmdEditDetail.Enabled = blnHaveData
   cmdDeleteDetail.Enabled = blnHaveData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HaveData")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Sub

Private Function GetExamineRes(ByVal exRes As String) As String
On Error GoTo ErrHandle
   
   Select Case exRes
     Case gExamine.Head
        GetExamineRes = gExamine.HeadName
     Case gExamine.Committee
        GetExamineRes = gExamine.CommitteeName
     Case gExamine.Operater
        GetExamineRes = gExamine.OperaterName
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetExamineRes")
   Err.Raise gErrhandler.LastErrNo, "GetExamineRes", gErrhandler.LastErrMsg
End Function

Private Sub AfterGetData()
On Error GoTo ErrHandle
   
   Call SetUI
   Call SetRefDocOption
   Call CalculateTotal
   Call SetLabelMofDoc
   
   FormMode = Ready
   Call SetFormMode(FormMode)
   Call SetFocusControl(txtF1281)
   
   Call SetLabelConsignee
   
   f1281_data.SET_SVC_TYPE = REF_TYPE

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "AfterGetData")
    Err.Raise gErrhandler.LastErrNo, "AfterGetData", gErrhandler.LastErrMsg
End Sub

Private Function GetFine() As Boolean
On Error GoTo ErrHandle
   
   GetFine = False
   
   If Not f1281_service.GetFine(f1281_data) Then GoTo BEFORE_EXIT
   
   GetFine = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFine")
   Err.Raise gErrhandler.LastErrNo, "GetFine", gErrhandler.LastErrMsg
End Function

Private Function LstF109() As Boolean
On Error GoTo ErrHandle
   
   LstF109 = False
   
   Dim frmSrh As frmEMSSB12
   Set frmSrh = New frmEMSSB12
   
   frmSrh.SET_BLN_F128 = True
   
   Call Load(frmSrh)
   
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f1281_data.SET_F109_NO = frmSrh.GET_F109_NO
   f1281_data.SET_F109_PERIOD_ID = frmSrh.GET_F109_PERIOD_ID
   
   LstF109 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF109")
   Err.Raise gErrhandler.LastErrNo, "LstF109", gErrhandler.LastErrMsg
End Function

Private Function GetRefF109() As Boolean
On Error GoTo ErrHandle
   
   GetRefF109 = False
   
   If Not f1281_service.GetRefF109(f1281_data) Then GoTo BEFORE_EXIT
   
   GetRefF109 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF109")
   Err.Raise gErrhandler.LastErrNo, "GetRefF109", gErrhandler.LastErrMsg
End Function

Private Function LstF128() As Boolean
On Error GoTo ErrHandle
   
   LstF128 = False
   
   Dim frmSrh As frmEMSSB26
   Set frmSrh = New frmEMSSB26
   
   frmSrh.SET_BLN_F1281 = True
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f1281_data.SET_F128_NO = frmSrh.GET_F128_NO
   
   LstF128 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF128")
   Err.Raise gErrhandler.LastErrNo, "LstF128", gErrhandler.LastErrMsg
End Function

Private Function GetRefF128() As Boolean
On Error GoTo ErrHandle
   
   GetRefF128 = False
   
   If Not f1281_service.GetRefF128(f1281_data) Then GoTo BEFORE_EXIT
   
   GetRefF128 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF128")
   Err.Raise gErrhandler.LastErrNo, "GetRefF128", gErrhandler.LastErrMsg
End Function

Private Function LstRefDetail() As Boolean
On Error GoTo ErrHandle
   
   LstRefDetail = False
   
   Dim i As Integer
   Dim j As Integer
   Dim Rowcount As Integer
   Dim f109d_id As String
   Dim f128d_id As String
   Dim tmpData() As String
   
   If f1281_data.GET_PAY_TYPE = E11_PAY_TYPE_PERIOD Then
      Rowcount = mCArray.ItemCount
   
      For i = 1 To Rowcount
         f109d_id = f109d_id & mCArray.data(i, GRID_DATA.COL_F109_D_ID) & "|"
         f128d_id = f128d_id & mCArray.data(i, GRID_DATA.COL_F128_D_ID) & "|"
      Next
   End If
   
   f1281_data.SET_REC_COUNT = Rowcount
   f1281_data.SET_F109_D_ID = f109d_id
   f1281_data.SET_F128_D_ID = f128d_id
   
   If Not f1281_service.LstRefDetail(f1281_data) Then GoTo BEFORE_EXIT
   
   If f1281_data.GET_F1281_ARRAY_D.ColumnCount <> GET_F1281.COL_COUNT Then
      Call f1281_data.GET_F1281_ARRAY_D.init(GET_F1281.COL_COUNT)
   End If
   
   Select Case f1281_data.GET_PAY_TYPE
      Case E11_PAY_TYPE_FULL
         ReDim tmpData(GET_F1281.COL_COUNT) As String
      
         For i = 1 To f1281_data.GET_F1281_ARRAY_LST.ItemCount
            For j = 0 To f1281_data.GET_F1281_ARRAY_LST.ColumnCount - 1
               tmpData(j + 1) = f1281_data.GET_F1281_ARRAY_LST.data(i, j)
            Next
         
            If Not f1281_data.GET_F1281_ARRAY_D.Add(tmpData) Then GoTo BEFORE_EXIT
         Next
      
      Case E11_PAY_TYPE_PERIOD
         Dim frmSrh As frmEMSSB16
         Set frmSrh = New frmEMSSB16
         
         frmSrh.SET_CARRAY_SELECT = f1281_data.GET_F1281_ARRAY_LST
         
         Call Load(frmSrh)
         Call frmSrh.Show(vbModal)
         
         If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
         
         Dim tmpArray As CgrdArray
         Dim pdata(GET_F1281.COL_COUNT) As String
         
         Dim delID As String
         Dim delCol As Integer
         Dim delCnt As Integer
         Dim delData() As String
         
         delData = Split(f1281_data.GET_REF_DEL_ID, "|")
              
         Select Case f1281_data.GET_REF_TYPE
            Case REF_TYPE_F109
               delCol = LST_REF_DETAIL.COL_F109_D_ID
               
            Case REF_TYPE_F128
               delCol = LST_REF_DETAIL.COL_F128_D_ID
         End Select
         
         Set tmpArray = frmSrh.GET_CARRAY_SELECT
         
         For i = 1 To tmpArray.ItemCount
            For j = 0 To tmpArray.ColumnCount - 1
               pdata(j + 1) = tmpArray.data(i, j)
            Next
            
            For j = 0 To UBound(delData) - 1
               If delData(j) = pdata(delCol) Then
                  delData(j) = ""
               End If
            Next
            
            If Not f1281_data.GET_F1281_ARRAY_D.Add(pdata) Then GoTo BEFORE_EXIT
         Next
         
         If FormMode = edit Then
            For i = 0 To UBound(delData) - 1
               If delData(i) <> "" Then
                  delID = delID & delData(i) & "|"
                  delCnt = delCnt + 1
               End If
            Next
            
            f1281_data.SET_REC_DEL_COUNT = delCnt
            f1281_data.SET_REF_DEL_ID = delID
         End If
         
         Call frmSrh.Clear
         Set frmSrh = Nothing
   End Select
   
   LstRefDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstRefDetail")
   Err.Raise gErrhandler.LastErrNo, "LstRefDetail", gErrhandler.LastErrMsg
End Function

Private Function LstF1281() As Boolean
On Error GoTo ErrHandle
   
   LstF1281 = False
   
   Dim frmSrh As frmEMSSB15
   Set frmSrh = New frmEMSSB15
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f1281_data.SET_F1281_NO = frmSrh.GET_F1281_NO
   
   Set frmSrh = Nothing
   
   LstF1281 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF1281")
   Err.Raise gErrhandler.LastErrNo, "LstF1281", gErrhandler.LastErrMsg
End Function

Private Function GetF1281() As Boolean
On Error GoTo ErrHandle
   
   GetF1281 = False
   
   If Not f1281_service.GetF1281(f1281_data) Then GoTo BEFORE_EXIT
   f1281_data.SET_LAST_F1281_NO = f1281_data.GET_F1281_NO
   
   GetF1281 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF1281")
   Err.Raise gErrhandler.LastErrNo, "GetF1281", gErrhandler.LastErrMsg
End Function

Private Function DeleteF1281() As Boolean
On Error GoTo ErrHandle
    
   DeleteF1281 = False
    
   If Not f1281_service.DelF1281(f1281_data) Then GoTo BEFORE_EXIT

   DeleteF1281 = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF1281")
   Err.Raise gErrhandler.LastErrNo, "DeleteF1281", gErrhandler.LastErrMsg
End Function

Private Function SaveF1281() As Boolean
On Error GoTo ErrHandle
    
    SaveF1281 = False
        
        Select Case FormMode
            Case Enum_ScrMode.Add
               If Not f1281_service.InsF1281(f1281_data) Then GoTo BEFORE_EXIT
            
            Case Enum_ScrMode.edit
               If Not f1281_service.UpdF1281(f1281_data) Then GoTo BEFORE_EXIT
        
            Case Enum_ScrMode.accept
               If Not ApprF1281(REQ_APPROVE) Then GoTo BEFORE_EXIT
        End Select

    SaveF1281 = True
    
BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SaveF1281")
    Err.Raise gErrhandler.LastErrNo, "SaveF1281", gErrhandler.LastErrMsg
End Function

Private Function ApprF1281(ByVal serviceOption As APPROVE_SERVICE_OPTION) As Boolean
On Error GoTo ErrHandle
   
   ApprF1281 = False
   
   Select Case serviceOption
      Case APPROVE_SERVICE_OPTION.CANCEL_APPROVE
         If Not MsgBox("ต้องการ" & cmdCancelApprove.Caption & "หรือไม่", _
                        vbQuestion + vbYesNo, _
                        cmdCancelApprove.Caption) = vbYes Then GoTo BEFORE_EXIT
   End Select
   
   If Not f1281_service.ApprF1281(serviceOption, f1281_data) Then GoTo BEFORE_EXIT
   
   Call SetDocStatus
   Call SetDebitStatus
   
   ApprF1281 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ApprF1281")
   Err.Raise gErrhandler.LastErrNo, "ApprF1281", gErrhandler.LastErrMsg
End Function

Private Function SendF1281(ByVal serviceOption As DEBIT_SERVICE_OPTION) As Boolean
On Error GoTo ErrHandle
   
   SendF1281 = False
   
   Select Case serviceOption
      Case DEBIT_SERVICE_OPTION.REQ_DEBIT
         If Not MsgBox("ต้องการ" & cmdDebitReq.Caption & "หรือไม่", _
                        vbQuestion + vbYesNo, _
                        cmdDebitReq.Caption) = vbYes Then GoTo BEFORE_EXIT
      
      Case DEBIT_SERVICE_OPTION.CANCEL_DEBIT
         If Not MsgBox("ต้องการ" & cmdCancelDebitReq.Caption & "หรือไม่", _
                        vbQuestion + vbYesNo, _
                        cmdCancelDebitReq.Caption) = vbYes Then GoTo BEFORE_EXIT
   End Select
   
   If Not f1281_service.SendF1281(serviceOption, f1281_data) Then GoTo BEFORE_EXIT
   
   Call SetDebitStatus
   
   SendF1281 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SendF1281")
   Err.Raise gErrhandler.LastErrNo, "SendF1281", gErrhandler.LastErrMsg
End Function

Private Function Validate() As Boolean
On Error GoTo ErrHandle
    
   Validate = False
      
   Dim i As Integer
   Dim refDoc As String
   
   If Not AccValidate_Lengh(txtF1281.Text, lblF1281.Caption, 1, txtF1281.maxLength, True, True) Then
      Call SetFocusControl(txtF1281)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskF1281Date.Text, "วันที่ใบตรวจรับ", True, True) Then
      Call SetFocusControl(mskF1281Date)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRefDoc.Text, lblRefDoc.Caption, 1, txtRefDoc.maxLength, True, True) Then
      Call SetFocusControl(txtRefDoc)
      GoTo BEFORE_EXIT
   End If
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         refDoc = f1281_data.GET_F109_ID
      
      Case REF_TYPE_F128
         refDoc = f1281_data.GET_F128_ID
   End Select
   
   If refDoc = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblRefDoc.Caption) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      Call SetFocusControl(txtRefDoc)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskF1281Date.Text, txtRefDocDate.Text, "วันที่ใบตรวจรับ", "วันที่" & Replace(lblRefDoc.Caption, "เลขที่", ""), DATECMP_LESSER) Then
      Call SetFocusControl(mskF1281Date)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskExpireDate.Text, lblExpireDate.Caption, True, False) Then
      Call SetFocusControl(mskExpireDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskExpireDate.Text, mskF1281Date.Text, lblExpireDate.Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
      Call SetFocusControl(mskExpireDate)
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount = 0 Then
      Call MsgBox(GetMsg(Missing_Data, "รายการสิ่งของที่จะตรวจรับ") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      If Not tabMenu.Selected(TAB_FORM.COL_ORDER) Then
         Call SetFrameSelect(TAB_FORM.COL_ORDER)
      End If
      grdData.row = i
      Call SetUI(GRID_SELECT)
      Call SetFocusControl(cmdAddDetail)
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, GRID_DATA.COL_QUANTITY) = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblQuantity.Caption & " แถวที่ " & i) _
                           , vbExclamation _
                           , MSG_TITLE_EXCLAMATION)
         If Not tabMenu.Selected(TAB_FORM.COL_ORDER) Then
            Call SetFrameSelect(TAB_FORM.COL_ORDER)
         End If
         grdData.row = i
         Call SetUI(GRID_SELECT)
         Call SetFocusControl(txtQuantity)
         GoTo BEFORE_EXIT
      End If
   Next

   If lblMofDocNo.ForeColor = CONST_TEXT_BLUE Then
      If Not AccValidate_Lengh(txtMofDocNo.Text, lblMofDocNo.Caption, 1, txtMofDocNo.maxLength, True, True) Then
         If Not tabMenu.Selected(TAB_FORM.COL_CONSIGN) Then
            Call SetFrameSelect(TAB_FORM.COL_CONSIGN)
         End If
         Call SetFocusControl(txtMofDocNo)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If lblMofDocDate.ForeColor = CONST_TEXT_BLUE Then
      If Not AccValidate_Date(mskMofDocDate.Text, lblMofDocDate.Caption, True, False) Then
         If Not tabMenu.Selected(TAB_FORM.COL_CONSIGN) Then
            Call SetFrameSelect(TAB_FORM.COL_CONSIGN)
         End If
         Call SetFocusControl(mskMofDocDate)
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(mskMofDocDate.Text, mskF1281Date.Text, lblMofDocDate.Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
         If Not tabMenu.Selected(TAB_FORM.COL_CONSIGN) Then
            Call SetFrameSelect(TAB_FORM.COL_CONSIGN)
         End If
         Call SetFocusControl(mskMofDocDate)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If lblConsigneeName.ForeColor = CONST_TEXT_BLUE Then
      If cboConsigneeName.Text = "" Then
         Call MsgBox(GetMsg(Missing_Data, lblConsigneeName.Caption & "ผู้รับพัสดุ") _
                           , vbExclamation _
                           , MSG_TITLE_EXCLAMATION)
         If Not tabMenu.Selected(TAB_FORM.COL_CONSIGN) Then
            Call SetFrameSelect(TAB_FORM.COL_CONSIGN)
         End If
         Call SetFocusControl(cboConsigneeName)
         GoTo BEFORE_EXIT
      End If
      
      Dim clsValidate As clsValidateCboOfficer
      Set clsValidate = New clsValidateCboOfficer
      clsValidate.GroupName = tabMenu.MenuName(TAB_FORM.COL_CONSIGN)
      
      If Not clsValidate.AddCombo(cboConsigneeName, True) Then
         If Not tabMenu.Selected(TAB_FORM.COL_CONSIGN) Then
            Call SetFrameSelect(TAB_FORM.COL_CONSIGN)
         End If
         Call SetFocusControl(cboConsigneeName)
         GoTo BEFORE_EXIT
      End If
      
      If Not clsValidate.Validate Then
         If Not tabMenu.Selected(TAB_FORM.COL_CONSIGN) Then
            Call SetFrameSelect(TAB_FORM.COL_CONSIGN)
         End If
         Call SetFocusControl(cboConsigneeName)
         GoTo BEFORE_EXIT
      End If
      Set clsValidate = Nothing
   End If
   
   If lblConsigneePos.ForeColor = CONST_TEXT_BLUE Then
      If Not AccValidate_Lengh(txtConsigneePos.Text, lblConsigneePos.Caption & "ผู้รับพัสดุ", 1, txtConsigneePos.maxLength, True, True) Then
         If Not tabMenu.Selected(TAB_FORM.COL_CONSIGN) Then
            Call SetFrameSelect(TAB_FORM.COL_CONSIGN)
         End If
         Call SetFocusControl(txtConsigneePos)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If lblConsigneeDate.ForeColor = CONST_TEXT_BLUE Then
      If Not AccValidate_Date(mskConsigneeDate.Text, lblConsigneeDate.Caption, True, True) Then
         If Not tabMenu.Selected(TAB_FORM.COL_CONSIGN) Then
            Call SetFrameSelect(TAB_FORM.COL_CONSIGN)
         End If
         Call SetFocusControl(mskConsigneeDate)
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(mskConsigneeDate.Text, mskF1281Date.Text, lblConsigneeDate.Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
         If Not tabMenu.Selected(TAB_FORM.COL_CONSIGN) Then
            Call SetFrameSelect(TAB_FORM.COL_CONSIGN)
         End If
         Call SetFocusControl(mskConsigneeDate)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_BudgetYear(txtBudgetYear.Text, lblBudgetYear.Caption) Then
      If Not tabMenu.Selected(TAB_FORM.COL_CONTRACT) Then
         Call SetFrameSelect(TAB_FORM.COL_CONTRACT)
      End If
      Call SetFocusControl(txtBudgetYear)
      GoTo BEFORE_EXIT
   End If
   
   If mskGFDate <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskGFDate.Text, mskF1281Date.Text, lblGFDate.Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
            If Not tabMenu.Selected(TAB_FORM.COL_CONTRACT) Then
               Call SetFrameSelect(TAB_FORM.COL_CONTRACT)
            End If
            Call SetFocusControl(mskGFDate)
            GoTo BEFORE_EXIT
      End If
   End If
   
   Validate = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function ValidateDtl() As Boolean
On Error GoTo ErrHandle

   ValidateDtl = False
   
   If Not AccValidate_Number(txtQuantity.Text, lblQuantity.Caption, True, True) Then
      Call SetFocusControl(txtQuantity)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number_FromTo(txtQuantity.Text, txtRemainQuantity.Text, lblQuantity.Caption, lblRemainQuantity.Caption) Then
      Call SetFocusControl(txtQuantity)
      GoTo BEFORE_EXIT
   End If
   
   ValidateDtl = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDtl")
   Err.Raise gErrhandler.LastErrNo, "ValidateDtl", gErrhandler.LastErrMsg
End Function

Private Sub cmdExit_Click()
   Call Me.Hide
   RaiseEvent UnloadForm
   Call Unload(Me)
End Sub

Private Sub frmDetail_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
'   If frmDetail.GET_BLN_EDIT_MODE Then
   f1281_data.SET_TOTAL_FINE_AMT = frmDetail.GET_FINE_AMOUNT
   f1281_data.SET_FINE_AMOUNT = frmDetail.GET_FINE_AMOUNT
   f1281_data.SET_FINE_REMARK = frmDetail.GET_REMARK
   f1281_data.SET_FINE_FLAG = IIf(frmDetail.GET_FINE_FLAG, FLAG_Y, FLAG_N)
'   End If
   Call CalculateTotal
   Call SetUI(CONSIGN_FINE)
   
   Set frmDetail = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmDetail_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call SetUI(GRID_SELECT)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskConsigneeDate_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   'Call SetLabelConsignee

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskConsigneeDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMofDocDate_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Call SetLabelMofDoc

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMofDocDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optF109_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   f1281_data.SET_REF_TYPE = REF_TYPE_F109
   
   If f1281_data.GET_F128_ID <> "" Then
      Call ClearUI(REF)
   End If
   
   Call SetRefDocOption

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optF109_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optF128_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   f1281_data.SET_REF_TYPE = REF_TYPE_F128
   
   If f1281_data.GET_F109_ID <> "" Then
      Call ClearUI(REF)
   End If
   
   Call SetRefDocOption

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optF128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub tabMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   Call SetFrameSelect(Index)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtConsigneePos_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If

   'Call SetLabelConsignee

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtConsigneePos_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   If f1281_data.GET_F1281_ID = "" Then GoTo BEFORE_EXIT
   
   Call ClearUI(F1281_NO_DOC)
   Call SetDocStatus
   Call SetDebitStatus
   Call SetRefDocOption
   
   FormMode = initial
   Call SetFormMode(FormMode)
   
   If Not tabMenu.Selected(TAB_FORM.COL_ORDER) Then
      Call SetFrameSelect(TAB_FORM.COL_ORDER)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      Call SetFocusControl(txtF1281)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF1281.Text, lblF1281.Caption, 1, txtF1281.maxLength, True, False) Then
      Call SetFocusControl(txtF1281)
      GoTo BEFORE_EXIT
   End If
   
   f1281_data.SET_F1281_NO = txtF1281.Text
   If Not GetF1281 Then GoTo BEFORE_EXIT
   Call AfterGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMofDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetLabelMofDoc
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMofDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtTotalPrice.Text = Format_Number(val(UnFormat_Number(txtRefPrice.Text)) * _
                        val(UnFormat_Number(txtQuantity.Text)), , , True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDoc_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         If f1281_data.GET_F109_ID = "" Then GoTo BEFORE_EXIT
      
      Case REF_TYPE_F128
         If f1281_data.GET_F128_ID = "" Then GoTo BEFORE_EXIT
   End Select
   
   Call ClearUI(REF_NO_DOC)
   Call SetRefDocPayType
   Call HaveData
   
   Call SetFocusControl(txtRefDoc)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDoc_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDoc_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtRefDoc.Text, lblRefDoc.Caption, 1, txtRefDoc.maxLength, True, False) Then
      Call SetFocusControl(txtRefDoc)
      GoTo BEFORE_EXIT
   End If

   Call ClearUI(GRID_ORDER)
   
   Select Case f1281_data.GET_REF_TYPE
      Case REF_TYPE_F109
         f1281_data.SET_F109_NO = txtRefDoc.Text
         If Not GetRefF109 Then GoTo BEFORE_EXIT
         
      Case REF_TYPE_F128
         f1281_data.SET_F128_NO = txtRefDoc.Text
         If Not GetRefF128 Then GoTo BEFORE_EXIT
   End Select
   
   Dim blnCalTotal As Boolean
   
   If f1281_data.GET_PAY_TYPE = E11_PAY_TYPE_FULL Then
      If Not LstRefDetail Then GoTo BEFORE_EXIT
      Call ModifyF128PayFull
      
      blnCalTotal = True
   End If
   
   Call SetUI(REF_NO_DOC)
   Call SetRefDocPayType
   Call HaveData
   
   If blnCalTotal Then Call CalculateTotal

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDoc_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetLabelMofDoc
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

