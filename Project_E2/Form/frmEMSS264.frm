VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS264 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9435
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12300
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   12300
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   93
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   41
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame FrameTab 
      BackColor       =   &H00E8EFE0&
      Height          =   2535
      Index           =   1
      Left            =   6990
      TabIndex        =   51
      Top             =   510
      Width           =   5745
      Begin VB.ComboBox cboReceiptPrv 
         Height          =   315
         Left            =   2205
         TabIndex        =   10
         Top             =   1320
         Width           =   1905
      End
      Begin EMS.SmartTextBox txtReceiptFax 
         Height          =   315
         Left            =   2205
         TabIndex        =   13
         Top             =   1680
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtReceiptPostcode 
         Height          =   315
         Left            =   5320
         TabIndex        =   11
         Top             =   1320
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtReceiptTel 
         Height          =   315
         Left            =   8505
         TabIndex        =   12
         Top             =   1320
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtReceiptAddr2 
         Height          =   315
         Left            =   2205
         TabIndex        =   9
         Top             =   960
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtReceiptAddr1 
         Height          =   315
         Left            =   2205
         TabIndex        =   8
         Top             =   600
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label lblReceiptAddr1 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ที่อยู่บรรทัดที่ 1"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1110
         TabIndex        =   57
         Top             =   600
         Width           =   1020
      End
      Begin VB.Label lblReceiptAddr2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ที่อยู่บรรทัดที่ 2"
         Height          =   195
         Left            =   1110
         TabIndex        =   56
         Top             =   960
         Width           =   1035
      End
      Begin VB.Label lblReceiptPrv 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "จังหวัด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1680
         TabIndex        =   55
         Top             =   1320
         Width           =   465
      End
      Begin VB.Label lblReceiptTel 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรศัพท์"
         Height          =   195
         Left            =   7830
         TabIndex        =   54
         Top             =   1320
         Width           =   615
      End
      Begin VB.Label lblReceiptPostcode 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "รหัสไปรษณีย์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4335
         TabIndex        =   53
         Top             =   1320
         Width           =   930
      End
      Begin VB.Label lblReceiptFax 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรสาร"
         Height          =   195
         Left            =   1620
         TabIndex        =   52
         Top             =   1680
         Width           =   525
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   3510
      TabIndex        =   37
      Top             =   6720
      Width           =   1125
   End
   Begin VB.CommandButton cmdHistory 
      Caption         =   "ประวัติการเปลี่ยน"
      Height          =   375
      Left            =   7335
      TabIndex        =   40
      Top             =   6720
      Width           =   1545
   End
   Begin VB.CommandButton cmdChange 
      Caption         =   "เปลี่ยนชื่อ/รหัส"
      Height          =   375
      Left            =   4680
      TabIndex        =   39
      Top             =   6720
      Width           =   1455
   End
   Begin VB.CommandButton cmdSort 
      Caption         =   "จัดลำดับ"
      Height          =   375
      Left            =   6180
      TabIndex        =   38
      Top             =   6720
      Width           =   1125
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2340
      TabIndex        =   36
      Top             =   6720
      Width           =   1125
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1170
      TabIndex        =   35
      Top             =   6720
      Width           =   1125
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   34
      Top             =   6720
      Width           =   1125
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   42
      Top             =   6705
      Width           =   1335
   End
   Begin VB.Frame FrameTab 
      BackColor       =   &H00E8EFE0&
      Height          =   2715
      Index           =   3
      Left            =   0
      TabIndex        =   59
      Top             =   7080
      Width           =   12000
      Begin VB.ComboBox cboConPrv 
         Height          =   315
         Left            =   2625
         TabIndex        =   28
         Top             =   1890
         Width           =   1905
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   315
         Left            =   2625
         TabIndex        =   22
         Top             =   450
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   17
         Mask            =   "#-####-#####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.CheckBox chkCopyReceiptForCon 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ใช้ที่อยู่เดียวกับใบเสร็จ"
         Height          =   285
         Left            =   2625
         TabIndex        =   21
         Top             =   120
         Width           =   1950
      End
      Begin EMS.SmartTextBox txtConMobile 
         Height          =   315
         Left            =   2625
         TabIndex        =   31
         Top             =   2250
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtConLastName 
         Height          =   315
         Left            =   7305
         TabIndex        =   25
         Top             =   810
         Width           =   3165
         _ExtentX        =   5583
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtConTitleName 
         Height          =   315
         Left            =   2625
         TabIndex        =   23
         Top             =   810
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   15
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
      Begin EMS.SmartTextBox txtConFirstName 
         Height          =   315
         Left            =   3870
         TabIndex        =   24
         Top             =   810
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtConFax 
         Height          =   315
         Left            =   5730
         TabIndex        =   32
         Top             =   2250
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtConPostcode 
         Height          =   315
         Left            =   5730
         TabIndex        =   29
         Top             =   1890
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtConTel 
         Height          =   315
         Left            =   8610
         TabIndex        =   30
         Top             =   1890
         Width           =   1860
         _ExtentX        =   3281
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtConAddr2 
         Height          =   315
         Left            =   2625
         TabIndex        =   27
         Top             =   1530
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtConAddr1 
         Height          =   315
         Left            =   2625
         TabIndex        =   26
         Top             =   1170
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtConEmail 
         Height          =   315
         Left            =   8610
         TabIndex        =   33
         Top             =   2250
         Width           =   1860
         _ExtentX        =   3281
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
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
      Begin VB.Label lblConEmail 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "อีเมล์"
         Height          =   195
         Left            =   8190
         TabIndex        =   92
         Top             =   2280
         Width           =   360
      End
      Begin VB.Label lblConAddr1 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ที่อยู่บรรทัดที่ 1"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1545
         TabIndex        =   91
         Top             =   1200
         Width           =   1020
      End
      Begin VB.Label lblConAddr2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ที่อยู่บรรทัดที่ 2"
         Height          =   195
         Left            =   1560
         TabIndex        =   90
         Top             =   1560
         Width           =   1035
      End
      Begin VB.Label lblConPrv 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "จังหวัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2100
         TabIndex        =   89
         Top             =   1920
         Width           =   465
      End
      Begin VB.Label lblConTel 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรศัพท์"
         Height          =   195
         Left            =   7935
         TabIndex        =   88
         Top             =   1920
         Width           =   615
      End
      Begin VB.Label lblConPostcode 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "รหัสไปรษณีย์"
         Height          =   195
         Left            =   4740
         TabIndex        =   87
         Top             =   1920
         Width           =   930
      End
      Begin VB.Label lblConFax 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรสาร"
         Height          =   195
         Left            =   5145
         TabIndex        =   86
         Top             =   2280
         Width           =   525
      End
      Begin VB.Label lblConMobile 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรศัพท์เคลื่อนที่"
         Height          =   195
         Left            =   1365
         TabIndex        =   64
         Top             =   2280
         Width           =   1200
      End
      Begin VB.Label lblConTitle 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "คำนำหน้า"
         Height          =   195
         Left            =   1905
         TabIndex        =   63
         Top             =   855
         Width           =   675
      End
      Begin VB.Label lblConFirstName 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ชื่อ"
         Height          =   195
         Left            =   3585
         TabIndex        =   62
         Top             =   855
         Width           =   675
      End
      Begin VB.Label lblConLastName 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "สกุล"
         Height          =   195
         Left            =   6930
         TabIndex        =   61
         Top             =   855
         Width           =   285
      End
      Begin VB.Label lblConCardID 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "หมายเลขบัตรประจำตัวประชาชน"
         Height          =   195
         Left            =   330
         TabIndex        =   60
         Top             =   495
         Width           =   2250
      End
   End
   Begin VB.Frame FrameTab 
      BackColor       =   &H00E8EFE0&
      Height          =   2490
      Index           =   2
      Left            =   6930
      TabIndex        =   58
      Top             =   480
      Width           =   5685
      Begin VB.ComboBox cboDocPrv 
         Height          =   315
         Left            =   2205
         TabIndex        =   17
         Top             =   1320
         Width           =   1905
      End
      Begin VB.CheckBox chkCopyReceiptForDoc 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ใช้ที่อยู่เดียวกับใบเสร็จ"
         Height          =   285
         Left            =   2205
         TabIndex        =   14
         Top             =   225
         Width           =   1950
      End
      Begin EMS.SmartTextBox txtDocFax 
         Height          =   315
         Left            =   2205
         TabIndex        =   20
         Top             =   1680
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtDocPostcode 
         Height          =   315
         Left            =   5320
         TabIndex        =   18
         Top             =   1320
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtDocTel 
         Height          =   315
         Left            =   8505
         TabIndex        =   19
         Top             =   1320
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtDocAddr2 
         Height          =   315
         Left            =   2205
         TabIndex        =   16
         Top             =   960
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtDocAddr1 
         Height          =   315
         Left            =   2205
         TabIndex        =   15
         Top             =   600
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label lblDocFax 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรสาร"
         Height          =   195
         Left            =   1620
         TabIndex        =   85
         Top             =   1680
         Width           =   525
      End
      Begin VB.Label lblDocPostcode 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "รหัสไปรษณีย์"
         Height          =   195
         Left            =   4335
         TabIndex        =   84
         Top             =   1320
         Width           =   930
      End
      Begin VB.Label lblDocTel 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรศัพท์"
         Height          =   195
         Left            =   7830
         TabIndex        =   83
         Top             =   1320
         Width           =   615
      End
      Begin VB.Label lblDocPrv 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "จังหวัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1680
         TabIndex        =   82
         Top             =   1320
         Width           =   465
      End
      Begin VB.Label lblDocAddr2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ที่อยู่บรรทัดที่ 2"
         Height          =   195
         Left            =   1110
         TabIndex        =   81
         Top             =   960
         Width           =   1035
      End
      Begin VB.Label lblDocAddr1 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ที่อยู่บรรทัดที่ 1"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1110
         TabIndex        =   80
         Top             =   600
         Width           =   1020
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame FrameTab 
         BackColor       =   &H00E8EFE0&
         Height          =   2715
         Index           =   0
         Left            =   210
         TabIndex        =   43
         Top             =   3150
         Width           =   11220
         Begin EMS.SmartTextBox txtRenterWebsite 
            Height          =   315
            Left            =   2205
            TabIndex        =   5
            Top             =   1290
            Width           =   7680
            _ExtentX        =   13547
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   9999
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
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   2205
            TabIndex        =   3
            Top             =   570
            Width           =   2700
            _ExtentX        =   4763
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
         Begin VB.ComboBox cboRenterOrgCenter 
            Height          =   315
            ItemData        =   "frmEMSS264.frx":0000
            Left            =   7200
            List            =   "frmEMSS264.frx":000A
            TabIndex        =   4
            Top             =   930
            Width           =   2715
         End
         Begin EMS.SmartTextBox txtRenterDohLevel 
            Height          =   315
            Left            =   7200
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   570
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtRenterTaxID 
            Height          =   315
            Left            =   7200
            TabIndex        =   2
            Top             =   210
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Left            =   2205
            TabIndex        =   1
            Top             =   210
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   5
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
         Begin EMS.SmartTextBox txtRenterParentName 
            Height          =   315
            Left            =   2205
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   930
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ใช้งาน"
            Height          =   330
            Left            =   2205
            TabIndex        =   7
            Top             =   1965
            Value           =   1  'Checked
            Width           =   825
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2205
            TabIndex        =   6
            Top             =   1650
            Width           =   7680
            _ExtentX        =   13547
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   9999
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
         Begin VB.Label lblRenterWebsite 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "Web Site"
            Height          =   195
            Left            =   1470
            TabIndex        =   79
            Top             =   1320
            Width           =   660
         End
         Begin VB.Label lblRenterParent 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ภายใต้สังกัดหน่วยงาน"
            Height          =   195
            Left            =   585
            TabIndex        =   67
            Top             =   960
            Width           =   1545
         End
         Begin VB.Label lblRenterDohLevel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ระดับหน่วยงาน"
            Height          =   195
            Left            =   6075
            TabIndex        =   66
            Top             =   600
            Width           =   1065
         End
         Begin VB.Label lblRenterTaxID 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลขประจำตัวผู้เสียภาษี"
            Height          =   195
            Left            =   5580
            TabIndex        =   65
            Top             =   240
            Width           =   1560
         End
         Begin VB.Label lblRenterCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสผู้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1485
            TabIndex        =   48
            Top             =   240
            Width           =   645
         End
         Begin VB.Label lblRenterName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ชื่อหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1245
            TabIndex        =   47
            Top             =   600
            Width           =   885
         End
         Begin VB.Label lblRenterOrgCenter 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ส่วนกลาง/ส่วนภูมิภาค"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5625
            TabIndex        =   46
            Top             =   960
            Width           =   1515
         End
         Begin VB.Label lblRemark 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   1455
            TabIndex        =   45
            Top             =   1650
            Width           =   675
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   1665
            TabIndex        =   44
            Top             =   2010
            Width           =   465
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   405
         Left            =   225
         TabIndex        =   70
         Top             =   6210
         Width           =   11055
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   71
            TabStop         =   0   'False
            Top             =   45
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3540
            TabIndex        =   72
            TabStop         =   0   'False
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   73
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9180
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   78
            Top             =   45
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8220
            TabIndex        =   77
            Top             =   45
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   76
            Top             =   45
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   75
            Top             =   45
            Width           =   555
         End
      End
      Begin MSComctlLib.TreeView tvRenter 
         Height          =   2580
         Left            =   270
         TabIndex        =   49
         Top             =   315
         Width           =   11130
         _ExtentX        =   19632
         _ExtentY        =   4551
         _Version        =   393217
         LabelEdit       =   1
         LineStyle       =   1
         Style           =   7
         Appearance      =   1
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   495
         Left            =   225
         TabIndex        =   50
         Top             =   3060
         Width           =   11220
         _ExtentX        =   19711
         _ExtentY        =   873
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
   End
End
Attribute VB_Name = "frmEMSS264"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS264"
Private Const SCREEN_ID = "EMSS264"
Private Const TITLE_NAME = "ข้อมูลทะเบียนผู้เช่ากรมทางหลวง"

Private Const MENU_NAME_0 = "รายละเอียดผู้เช่า"
Private Const MENU_NAME_1 = "ที่อยู่ตามใบเสร็จ"
Private Const MENU_NAME_2 = "ที่อยู่สำหรับจัดส่งเอกสาร"
Private Const MENU_NAME_3 = "ผู้ติดต่อ"

Private Const CONST_RENTER_CODE_MASTER = "00000"
Private Const CONST_RENTER_NAME_MASTER = "กรมทางหลวง"

Private Const CONST_SERVICE_OPTION_1 As String = "1"
Private Const CONST_SERVICE_OPTION_2 As String = "2"
Private Const CONST_FLAG_TYPE_1 As String = "1"
Private Const CONST_FLAG_TYPE_2 As String = "2"
Private Const CONST_RENTER_TYPE_DOH As String = "A"
Private Const CONST_CHECK As String = "1"
Private Const CONST_UNCHECK As String = "0"
Private Const CONST_RENTER_ORDER_DEFAULT As String = "0"
Private Const CONST_RENTER_DOH_LEVEL_D As String = "D" 'ระดับกรม
Private Const CONST_RENTER_DOH_LEVEL_R As String = "R" 'ระดับสำนัก/ศูนย์/กอง
Private Const CONST_RENTER_DOH_LEVEL_P As String = "P" 'ระดับแขวง/ส่วน
Private Const CONST_RENTER_DOH_LEVEL_A As String = "A" ' ระดับหมวด
Private Const CONST_RENTER_NAME_LIKE_N As String = "N"
Private Const CONST_RENTER_TAX_ID_LIKE_N As String = "N"

Private Const CONST_RENTER_DOH_LEVEL_D_DESC As String = "ระดับกรม (Department)"
Private Const CONST_RENTER_DOH_LEVEL_R_DESC As String = "ระดับสำนัก/ศูนย์/กอง (Region)"
Private Const CONST_RENTER_DOH_LEVEL_P_DESC As String = "ระดับแขวง/ส่วน (Province)"
Private Const CONST_RENTER_DOH_LEVEL_A_DESC As String = "ระดับหมวด (Amphur)"


Private Const CONST_COL_COUNT = 53

Private Const CN_RENTER_ID = 0
Private Const CN_RENTER_TYPE = 1
Private Const CN_RENTER_CODE = 2
Private Const CN_RENTER_DOH_LEVEL = 3
Private Const CN_RENTER_DOH_LEVEL_DESC = 4
Private Const CN_RENTER_DOH_ORDER = 5
Private Const CN_RENTER_PARENT_ID = 6
Private Const CN_RENTER_PARENT_CODE = 7
Private Const CN_RENTER_PARENT_NAME = 8
Private Const CN_RENTER_ORG_CENTER = 9
Private Const CN_RENTER_ORDER = 10

Private Const CN_RENTER_ORG_TYPE_CODE = 11
Private Const CN_RENTER_ORG_TYPE_NAME = 12
Private Const CN_RENTER_TAX_ID = 13
Private Const CN_RENTER_CARD_ID = 14
Private Const CN_RENTER_TITLE_NAME = 15
Private Const CN_RENTER_FIRST_NAME = 16
Private Const CN_RENTER_LAST_NAME = 17
Private Const CN_RENTER_WEBSITE = 18
Private Const CN_RENTER_MOBILE = 19
Private Const CN_RECEIPT_ADDR1 = 20

Private Const CN_RECEIPT_ADDR2 = 21
Private Const CN_RECEIPT_PRV_ID = 22
Private Const CN_RECEIPT_PRV_NAME = 23
Private Const CN_RECEIPT_POSTCODE = 24
Private Const CN_RECEIPT_TEL = 25
Private Const CN_RECEIPT_FAX = 26
Private Const CN_DOC_ADDR1 = 27
Private Const CN_DOC_ADDR2 = 28
Private Const CN_DOC_PRV_ID = 29
Private Const CN_DOC_PRV_NAME = 30

Private Const CN_DOC_POSTCODE = 31
Private Const CN_DOC_TEL = 32
Private Const CN_DOC_FAX = 33
Private Const CN_CON_CARD_ID = 34
Private Const CN_CON_TITLE_NAME = 35
Private Const CN_CON_FIRST_NAME = 36
Private Const CN_CON_LAST_NAME = 37
Private Const CN_CON_ADDR1 = 38
Private Const CN_CON_ADDR2 = 39
Private Const CN_CON_PRV_ID = 40

Private Const CN_CON_PRV_NAME = 41
Private Const CN_CON_POSTCODE = 42
Private Const CN_CON_TEL = 43
Private Const CN_CON_FAX = 44
Private Const CN_CON_MOBILE = 45
Private Const CN_CON_EMAIL = 46
Private Const CN_REMARK = 47
Private Const CN_STATUS = 48
Private Const CN_CREATE_USER = 49
Private Const CN_CREATE_DATETIME = 50

Private Const CN_UPDATE_USER = 51
Private Const CN_UPDATE_DATETIME = 52

Private mTmpRenterID As String
Private mRenterID As String
Private mRenterCode As String
Private mRenterName As String
Private mRenterDohLevelName As String
Private mRenterParentName As String

Private mStatus As String
Private mStartDate As String
Private mRemark As String
Private mRenterParentID As String
Private mRenterDohLevelID As String
Private mRenterOrgCenter As String
Private mRenterOrgCenterName As String
Private mRenterOrgTypeCode As String
Private mReceiptPrvID As String
Private mReceiptPrvName As String
Private mDocPrvID As String
Private mDocPrvName As String
Private mConPrvID As String
Private mConPrvName As String

Private mRenterOrgTypeCount As Long
Private mReceiptCount As Long
Private mDocCount As Long
Private mConCount As Long

Private mOrgCenter() As String
Private mRenterOrgType() As String
Private mReceiptPrv() As String
Private mDocPrv() As String
Private mConPrv() As String

Private m_sCurNode As String
Private m_isExpanded As Boolean
Private mSCREEN_NO As String
Private mLock As clsLockUI
Private iMode As Enum_ScrMode
Private mNodeTag As Long
Private Const FilterPic = "CSV (*.csv)|*.csv"

Private mArray As CgrdArray

Public Property Get gRENTER_ID() As String
   gRENTER_ID = mTmpRenterID
End Property

'================================== Sub Program ==================================

Private Sub ForeverLocked()
On Error GoTo ErrHandle

   txtCreateUser.Locked = True
   txtCreateDate.Locked = True
   txtUpdateUser.Locked = True
   txtUpdateDate.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   Err.Raise gErrhandler.LastErrNo, "ForeverLocked", gErrhandler.LastErrMsg
End Sub

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)
      Call .AddMenu(MENU_NAME_3)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub setTab()
On Error GoTo ErrHandle

   stbMainMenu.DrawImage
  
  Dim i As Integer
  
  For i = 0 To 3
   FrameTab(i).Left = 225
   FrameTab(i).top = 3400
   FrameTab(i).Width = 11220
   FrameTab(i).Height = 2715
  Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTab")
   Err.Raise gErrhandler.LastErrNo, "setTab", gErrhandler.LastErrMsg
End Sub


Private Sub chkCopyReceiptForCon_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call RenderField(CONST_FLAG_TYPE_2)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkCopyReceiptForCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub RenderField(FlagType As Integer)
On Error GoTo ErrHandle
Dim s_RECEIPT_PRV_ID As String
Dim s_RECEIPT_PRV_NAME As String

s_RECEIPT_PRV_ID = ""
s_RECEIPT_PRV_NAME = ""

If FlagType = 1 Then
   If chkCopyReceiptForDoc.value = CONST_CHECK Then
      txtDocAddr1.Text = txtReceiptAddr1.Text
      txtDocAddr2.Text = txtReceiptAddr2.Text
      
      s_RECEIPT_PRV_ID = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 0))
      s_RECEIPT_PRV_NAME = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 3))
      mDocPrvID = s_RECEIPT_PRV_ID
      mDocPrvName = s_RECEIPT_PRV_NAME
      cboDocPrv.Text = s_RECEIPT_PRV_NAME
      
      txtDocPostcode.Text = txtReceiptPostcode.Text
      txtDocTel.Text = txtReceiptTel.Text
      txtDocFax.Text = txtReceiptFax.Text
   End If
ElseIf FlagType = 2 Then
   If chkCopyReceiptForCon.value = CONST_CHECK Then
      txtConAddr1.Text = txtReceiptAddr1.Text
      txtConAddr2.Text = txtReceiptAddr2.Text
      
      s_RECEIPT_PRV_ID = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 0))
      s_RECEIPT_PRV_NAME = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 3))
      mConPrvID = s_RECEIPT_PRV_ID
      mConPrvName = s_RECEIPT_PRV_NAME
      cboConPrv.Text = s_RECEIPT_PRV_NAME
      
      txtConPostcode.Text = txtReceiptPostcode.Text
      txtConTel.Text = txtReceiptTel.Text
      txtConFax.Text = txtReceiptFax.Text
   End If
End If

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderField")
   Err.Raise gErrhandler.LastErrNo, "RenderField", gErrhandler.LastErrMsg
End Sub


Private Sub chkCopyReceiptForDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call RenderField(CONST_FLAG_TYPE_1)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkCopyReceiptForCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mRenterCode = "" Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "หน่วยงานที่สังกัด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdAdd.Enabled Then cmdAdd.SetFocus
      GoTo BEFORE_EXIT
'      Call MsgBox("กรุณาเลือกหน่วยงานที่สังกัด", vbOKOnly, "แจ้งเตือน")
'      GoTo BEFORE_EXIT
   End If

   If mRenterDohLevelID = CONST_RENTER_DOH_LEVEL_A Then
      Call MsgBox("ไม่สามารถเพิ่มข้อมูลในระดับนี้ได้", vbOKOnly, "แจ้งเตือน")
      GoTo BEFORE_EXIT
   Else
      Call RenterOrgLevelAuto
   End If

   iMode = Add
   Call SetMode(Me, iMode)
   
   tvRenter.Enabled = False
   
   Call ClearField
   Call SetButtonDetail
   Call manageButtonHead(iMode)
   
   chkStatus.value = Checked
   txtRenterDohLevel.Text = mRenterDohLevelName
   txtRenterParentName.Text = mRenterName
   'txtRenterParentName.Text = mRenterParentName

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

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   ' *** Call Service ***
   If Not CallService(gSASc, "E2_UpdRenterIn", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Edit Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function


Private Sub RenterOrgLevelAuto()
On Error GoTo ErrHandle

If mRenterDohLevelID = CONST_RENTER_DOH_LEVEL_D Then
   mRenterDohLevelID = CONST_RENTER_DOH_LEVEL_R
   mRenterDohLevelName = CONST_RENTER_DOH_LEVEL_R_DESC
ElseIf mRenterDohLevelID = CONST_RENTER_DOH_LEVEL_R Then
   mRenterDohLevelID = CONST_RENTER_DOH_LEVEL_P
   mRenterDohLevelName = CONST_RENTER_DOH_LEVEL_P_DESC
ElseIf mRenterDohLevelID = CONST_RENTER_DOH_LEVEL_P Then
   mRenterDohLevelID = CONST_RENTER_DOH_LEVEL_A
   mRenterDohLevelName = CONST_RENTER_DOH_LEVEL_A_DESC
End If

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderField")
   Err.Raise gErrhandler.LastErrNo, "RenderField", gErrhandler.LastErrMsg
End Sub


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If iMode = Add Then
      If tvRenter.Nodes.count > 0 Then
         iMode = Ready
      Else
         iMode = Add
      End If
      Call ClearField
   ElseIf iMode = edit Then
      iMode = Ready
   End If
   
   Refresh_Info val(tvRenter.SelectedItem.tag)
   
   mLock.UnlockUI

   Call SetMode(Me, iMode)
   Call SetButtonDetail
   Call manageButtonHead(iMode)
   tvRenter.Enabled = True
   mLock.UnlockUI
   tvRenter.SetFocus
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
Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mRenterCode = "" Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "หน่วยงานที่สังกัด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdDelete.Enabled Then cmdDelete.SetFocus
      GoTo BEFORE_EXIT
   End If

   Call MycmdDelete_Click
   
   If List_Renter() Then
      'ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   iMode = Ready
   Call SetButtonDetail
   Call manageButtonHead(iMode)
   mLock.UnlockUI
   tvRenter.SetFocus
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mRenterCode = "" Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "หน่วยงานที่สังกัด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdEdit.Enabled Then cmdEdit.SetFocus
      GoTo BEFORE_EXIT
   End If

   iMode = edit
   Call SetMode(Me, iMode)
   Call SetModeLocal(iMode)

   
   Call SetButtonDetail
   Call manageButtonHead(iMode)
   
   tvRenter.Enabled = False

   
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mRenterCode = "" Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "หน่วยงานที่สังกัด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdPrint.Enabled Then cmdPrint.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not PrintReport(errcode) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As Object
Dim pVSP As SVSP
Dim pSuccess As Boolean
   PrintReport = False
   Load frmPreview
   Set clsReport = New clsRptEMSS264
   Set pVSP = frmPreview.mSVSP
   clsReport.LET_VSP = pVSP
   
   clsReport.RENTER_CODE = txtRenterCode.Text
   clsReport.RENTER_TAX_ID = txtRenterTaxID.Text

   clsReport.RENTER_FIRST_NAME = txtRenterName.Text
   clsReport.RENTER_DOH_LEVEL_NAME = txtRenterDohLevel.Text
   clsReport.RENTER_PARENT_NAME = txtRenterParentName.Text
   clsReport.RENTER_ORG_CENTER = cboRenterOrgCenter.Text
   clsReport.RENTER_WEBSITE = txtRenterWebsite.Text
   clsReport.RENTER_REMARK = txtRemark.Text
   If chkStatus.value = Checked Then
      clsReport.RENTER_STATUS = ACTIVE_NAME
   Else
      clsReport.RENTER_STATUS = CANCEL_NAME
   End If

   clsReport.RECEIPT_ADDR1 = txtReceiptAddr1.Text
   clsReport.RECEIPT_ADDR2 = txtReceiptAddr2.Text
   clsReport.RECEIPT_PRV_NAME = cboReceiptPrv.Text
   clsReport.RECEIPT_POSTCODE = txtReceiptPostcode.Text
   clsReport.RECEIPT_TEL = txtReceiptTel.Text
   clsReport.RECEIPT_FAX = txtReceiptFax.Text

   clsReport.DOC_ADDR1 = txtDocAddr1.Text
   clsReport.DOC_ADDR2 = txtDocAddr2.Text
   clsReport.DOC_PRV_NAME = cboDocPrv.Text
   clsReport.DOC_POSTCODE = txtDocPostcode.Text
   clsReport.DOC_TEL = txtDocTel.Text
   clsReport.DOC_FAX = txtDocFax.Text

   clsReport.CON_CARD_ID = IIf(MaskEdBox1.Text = ClearMskEd(MaskEdBox1), "", MaskEdBox1.Text)
   clsReport.CON_TITLE_NAME = txtConTitleName.Text
   clsReport.CON_FIRST_NAME = txtConFirstName.Text
   clsReport.CON_LAST_NAME = txtConLastName.Text
   clsReport.CON_ADDR1 = txtConAddr1.Text
   clsReport.CON_ADDR2 = txtConAddr2.Text
   clsReport.CON_PRV_NAME = cboConPrv.Text
   clsReport.CON_POSTCODE = txtConPostcode.Text
   clsReport.CON_TEL = txtConTel.Text
   clsReport.CON_FAX = txtConFax.Text
   clsReport.CON_MOBILE = txtConMobile.Text
   clsReport.CON_EMAIL = txtConEmail.Text

   pSuccess = clsReport.PrintReport
   If pSuccess Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function


Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim Index As Long
   Dim i As Long
   Dim txt As String
   Dim sNode As Node
   If Not Validate_Data Then GoTo BEFORE_EXIT
   
   Index = tvRenter.SelectedItem.Index
   txt = txtRenterName.Text
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   Else
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   If Not List_Renter() Then
   End If
   
   
   tvRenter.Enabled = True
   
   mLock.UnlockUI
   If iMode = Add Then
      Set sNode = tvRenter.SelectedItem.Child
      For i = tvRenter.SelectedItem.Child.Index To tvRenter.SelectedItem.Children + tvRenter.SelectedItem.Child.Index
         If sNode.Text = txt Then
            sNode.Selected = True
            mNodeTag = sNode.tag
            Refresh_Info val(mNodeTag)
            tvRenter.SetFocus
            Exit For
         End If
         Set sNode = sNode.Next
      Next i
   Else
      tvRenter.SetFocus
   End If
   
   iMode = Ready
   Call SetButtonDetail
   Call manageButtonHead(iMode)
   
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

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim sProvince As String
Dim sRenterOrgCenter As String
Dim i As Long

   Validate_Data = False
   
   If Trim$(txtRenterCode.Text) = "" Then
      'Set mLock = New clsLockUI
      'Call mLock.init(Me)
      Call stbMainMenu_Click(0)
      stbMainMenu.Selected(0) = True
      Call GetResMsg(0, GetMsg(Missing_Data, lblRenterCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtRenterCode.Text)) < 5 Then
      Call stbMainMenu_Click(0)
      stbMainMenu.Selected(0) = True
      Call GetResMsg(0, GetMsg(No_Data_Match, lblRenterCode.Caption, "ข้อมูลต้องมี 5 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRenterName.Text) = "" Then
      Call stbMainMenu_Click(0)
      stbMainMenu.Selected(0) = True
      Call GetResMsg(0, GetMsg(Missing_Data, lblRenterName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRenterName.Enabled Then txtRenterName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboRenterOrgCenter.Text) = "" Then
      Call stbMainMenu_Click(0)
      stbMainMenu.Selected(0) = True
      Call GetResMsg(0, GetMsg(Missing_Data, lblRenterOrgCenter.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboRenterOrgCenter.Enabled Then cboRenterOrgCenter.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtReceiptAddr1.Text) = "" Then
      Call stbMainMenu_Click(1)
      stbMainMenu.Selected(1) = True
      Call GetResMsg(0, GetMsg(Missing_Data, lblReceiptAddr1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReceiptAddr1.Enabled Then txtReceiptAddr1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboReceiptPrv.Text = "" Then
      Call stbMainMenu_Click(1)
      stbMainMenu.Selected(1) = True
      Call GetResMsg(0, GetMsg(Missing_Data, lblReceiptPrv.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboReceiptPrv.Enabled Then cboReceiptPrv.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtReceiptPostcode.Text) = "" Then
      Call stbMainMenu_Click(1)
      stbMainMenu.Selected(1) = True
      Call GetResMsg(0, GetMsg(Missing_Data, lblReceiptPostcode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReceiptPostcode.Enabled Then txtReceiptPostcode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboReceiptPrv.Text) = "" Then
      Call stbMainMenu_Click(1)
      stbMainMenu.Selected(1) = True
      Call GetResMsg(0, GetMsg(Missing_Data, lblReceiptPrv.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboReceiptPrv.Enabled Then cboReceiptPrv.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

InsertData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   ' Call Service
   If Not CallService(gSASc, "E2_InsRenterIn", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim k As Long
Dim i As Long
Dim sRENTER_ORG_CENTER_ID As String
Dim sRENTER_ORG_TYPE_ID As String
Dim sRECEIPT_PRV_ID As String
Dim sDOC_PRV_ID As String
Dim sCON_PRV_ID As String
Dim sCON_CARD_ID As String

Input_InsVarData = False

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   sRENTER_ORG_CENTER_ID = ""
   sRENTER_ORG_TYPE_ID = ""
   sRECEIPT_PRV_ID = ""
   sDOC_PRV_ID = ""
   sCON_PRV_ID = ""
      
   If iMode = edit Then
      If Not SASDAddVar(gSASc, pSASD, "RENTER_ID", mRenterID) Then GoTo BEFORE_EXIT
   End If
   
   sRENTER_ORG_CENTER_ID = Trim$(mOrgCenter(cboRenterOrgCenter.listindex, 0))
   
   sRECEIPT_PRV_ID = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 0))
   
   If cboConPrv.listindex >= 0 Then
      sCON_PRV_ID = Trim$(mConPrv(cboConPrv.listindex, 0))
   End If
   
   If cboDocPrv.listindex >= 0 Then
      sDOC_PRV_ID = Trim$(mDocPrv(cboDocPrv.listindex, 0))
   End If

   If Not SASDAddVar(gSASc, pSASD, "RENTER_CODE", txtRenterCode.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If iMode = Add Then
   ' Mode Add ต้องใช้ ID ของตัวที่เลือก
      If Not SASDAddVar(gSASc, pSASD, "RENTER_PARENT_ID", mTmpRenterID) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If mRenterDohLevelID = CONST_RENTER_DOH_LEVEL_D Then
         If Not SASDAddVar(gSASc, pSASD, "RENTER_PARENT_ID", "") Then
            GoTo BEFORE_EXIT
         End If
      Else
         If Not SASDAddVar(gSASc, pSASD, "RENTER_PARENT_ID", mRenterParentID) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If Not SASDAddVar(gSASc, pSASD, "RENTER_DOH_LEVEL", mRenterDohLevelID) Then
      GoTo BEFORE_EXIT
   End If
   
  If iMode = Add Then
      If Not SASDAddVar(gSASc, pSASD, "RENTER_ORDER", CONST_RENTER_ORDER_DEFAULT) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RENTER_ORG_TYPE_CODE", sRENTER_ORG_TYPE_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RENTER_ORG_CENTER", sRENTER_ORG_CENTER_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RENTER_FIRST_NAME", txtRenterName.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RECEIPT_ADDR1", txtReceiptAddr1.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RECEIPT_PRV_ID", sRECEIPT_PRV_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RECEIPT_POSTCODE", txtReceiptPostcode.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkStatus.value = CONST_CHECK Then
      mStatus = ACTIVE_CODE
   Else
      mStatus = CANCEL_CODE
   End If
   If Not SASDAddVar(gSASc, pSASD, "STATUS", mStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT
   End If

  'RENTER_PARENT_ID
  
  'RENTER_ORDER

  If txtRenterTaxID.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "RENTER_TAX_ID", txtRenterTaxID.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtRenterWebsite.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "RENTER_WEBSITE", txtRenterWebsite.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
  If txtReceiptAddr2.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "RECEIPT_ADDR2", txtReceiptAddr2.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
  If sRECEIPT_PRV_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RECEIPT_PRV_ID", sRECEIPT_PRV_ID) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
  If txtReceiptTel.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "RECEIPT_TEL", txtReceiptTel.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtReceiptFax.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "RECEIPT_FAX", txtReceiptFax.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtDocAddr1.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "DOC_ADDR1", txtDocAddr1.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtDocAddr2.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "DOC_ADDR2", txtDocAddr2.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If sDOC_PRV_ID <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "DOC_PRV_ID", sDOC_PRV_ID) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtDocPostcode.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "DOC_POSTCODE", txtDocPostcode.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtDocTel.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "DOC_TEL", txtDocTel.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtDocFax.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "DOC_FAX", txtDocFax.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
  If MaskEdBox1.Text <> "" Then
     sCON_CARD_ID = Replace(MaskEdBox1.Text, "-", "")
     If Not SASDAddVar(gSASc, pSASD, "CON_CARD_ID", sCON_CARD_ID) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtConTitleName.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_TITLE_NAME", txtConTitleName.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtConFirstName.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_FIRST_NAME", txtConFirstName.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
  If txtConLastName.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_LAST_NAME", txtConLastName.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
   If txtConAddr1.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_ADDR1", txtConAddr1.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
   If txtConAddr2.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_ADDR2", txtConAddr2.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If sCON_PRV_ID <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_PRV_ID", sCON_PRV_ID) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtConPostcode.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_POSTCODE", txtConPostcode.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtConTel.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_TEL", txtConTel.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If

  If txtConFax.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_FAX", txtConFax.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
  If txtConMobile.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_MOBILE", txtConMobile.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
  If txtConEmail.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "CON_EMAIL", txtConEmail.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
  If txtRemark.Text <> "" Then
     If Not SASDAddVar(gSASc, pSASD, "REMARK", txtRemark.Text) Then
        GoTo BEFORE_EXIT
     End If
  End If
  
   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function


'=================================================================================

'===================================== Event =====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim s As String
Dim i As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mSCREEN_NO = SCREEN_ID
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   'cmdSearch.tag = "SEARCH"
   'cmdDoc_no.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdChange.tag = "CHANGE"
   cmdHistory.tag = "HISTORY"
   cmdSort.tag = "SORT"
   
   Set mArray = New CgrdArray
   mArray.init CONST_COL_COUNT

   Call InitForm_Style(Me, True, True)
   Call Set_TabMenu
   Call stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   
   Call SetCombo
   
   iMode = initial
   If List_Renter() Then
      iMode = Ready
      'ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   
   Call SetButtonDetail
   Call manageButtonHead(iMode)
   
   'Call LoadReport
  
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call setTab
   Call Refresh_Tab_Control(Me)
   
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

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer
    
'    If Not mLock.LockUI Then
'        Exit Sub
'    End If
   
   For iX = 0 To 3
      FrameTab(iX).Visible = False
   Next
   
   FrameTab(Index).Visible = True
   
   Select Case Index
   
   Case 0
   
   Case 1
      'txtReceiptAddr1.SetFocus
   Case 2
      'chkCopyReceiptForDoc.SetFocus
   Case 3
      'chkCopyReceiptForCon.SetFocus
   
   End Select
   
    
BEFORE_EXIT:
  ' If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'=================================================================================

'==================================== Button =====================================

Private Sub cmdSort_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS264_3
Dim rcode As Long
Dim data() As String
Dim pSASD As Long
Dim nodex As MSComctlLib.Node
Dim row As Long, i As Long, n As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mRenterCode = "" Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "หน่วยงานที่สังกัด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdAdd.Enabled Then cmdAdd.SetFocus
      GoTo BEFORE_EXIT
   End If

   Set frm = New frmEMSS264_3
   frm.gRENTER_CODE = mRenterCode
   frm.gOPTION_STATUS = True
   frm.gRENTER_NAME_LIKE = CONST_RENTER_NAME_LIKE_N
   frm.gRENTER_TAX_ID = CONST_RENTER_TAX_ID_LIKE_N
   frm.gRENTER_PARENT_ID = mRenterID
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mLock.UnlockUI
      Exit Sub
   End If
   n = frm.OrgCount
   ReDim data(0 To n - 1)
   For i = 0 To frm.OrgCount - 1
      data(i) = frm.orgId(i)
   Next i
   
'   If Not frm.SelectCancel Then
'      txtMakeMotor_id.Text = frm.gBrandId
'      txtMakeMotor_name.Text = frm.gBrandName
'   End If
   Unload frm
   
   
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add service input
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", CStr(n)) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 0 To n - 1
      If Not SASDAddVar_Array(gSASc, pSASD, "RENTER_ID", data(i), i) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   
   'Call service
   If Not CallService(gSASc, "E2_OrderRenterIn", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   'If Not SASC_CallService("ORG_OrderOrg", ErrMsg, g_lTOTrans) Then Exit Function
   'If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'm_sCurNode = m_ArrOrg(Row, CN_ORG_CODE) & m_ArrOrg(Row, CN_ORG_SUBCODE)
   m_sCurNode = mArray(row, CN_RENTER_ID)
   
   Set nodex = tvRenter.SelectedItem.Child
   While Not (nodex Is Nothing)
      tvRenter.Nodes.Remove nodex.Index
      Set nodex = tvRenter.SelectedItem.Child
   Wend
   
   If Not List_Renter() Then
   End If
   
   'cmdSort_Click = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChange_Click()
On Error GoTo ErrHandle
Dim s As String
Dim frm As frmEMSS264_2
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mRenterCode = "" Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "หน่วยงานที่สังกัด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdChange.Enabled Then cmdChange.SetFocus
      GoTo BEFORE_EXIT
   End If

   Set frm = New frmEMSS264_2
   frm.gOPTION_STATUS = True
   frm.gRENTER_ID = mRenterID
   frm.gRENTER_CODE = mRenterCode
   frm.gRENTER_NAME = mRenterName
   frm.gREMARK = mRemark
   frm.gSTART_DATE = mStartDate
   frm.gRENTER_PARENT_ID = mRenterParentID
   Load frm
   frm.Show vbModal

   Unload frm
   
   If Not List_Renter() Then
      'ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChange_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdHistory_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS264_1
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mRenterCode = "" Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "หน่วยงานที่สังกัด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdHistory.Enabled Then cmdHistory.SetFocus
      GoTo BEFORE_EXIT
   End If

   Set frm = New frmEMSS264_1
   frm.gOPTION_STATUS = True
   frm.gRENTER_ID = mRenterID
   frm.gRENTER_NAME = mRenterName
   Load frm
   frm.Show vbModal

   Unload frm

BEFORE_EXIT:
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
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

'=================================================================================
Private Function List_Renter() As Boolean
On Error GoTo ErrHandle
Dim cnode As Node
Dim xnode As Node
Dim pSASD As Long
Dim rcode As Long
Dim n As Long, i As Long
Dim pData() As String
Dim pDataReturn() As String
Dim lngRowCount As Long
Dim lngColCount As Long
'Dim arr(0 To CN_COL_COUNT - 1) As String

   List_Renter = False
      
   pSASD = gSASc.SASDAlloc
   
   'Input Param
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", CONST_SERVICE_OPTION_2) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "RENTER_TYPE", CONST_RENTER_TYPE_DOH) Then
      GoTo BEFORE_EXIT
   End If
      
   'Call service
   If Not CallService(gSASc, "E2_GetRenter", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check Data Return
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   

   
   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   
   'Mark Delete
   For Each cnode In tvRenter.Nodes
      cnode.tag = -1
   Next cnode
   
'   If cnode Is Nothing Then
'      GoTo BEFORE_EXIT
'   End If
   
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   
   mArray.Clear
   'n = val(g_SASC.GetValue("RECORD_COUNT"))
   'n = SASDGetValue(gSASc, rcode, ROW_COUNT)
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
   
      ReDim pData(CONST_COL_COUNT - 1) As String

      pData(CN_RENTER_ID) = pDataReturn(0)
      pData(CN_RENTER_TYPE) = pDataReturn(1)
      pData(CN_RENTER_CODE) = pDataReturn(2)
      pData(CN_RENTER_DOH_LEVEL) = pDataReturn(3)
      pData(CN_RENTER_DOH_LEVEL_DESC) = pDataReturn(4)
      pData(CN_RENTER_DOH_ORDER) = pDataReturn(5)
      pData(CN_RENTER_PARENT_ID) = pDataReturn(6)
      pData(CN_RENTER_PARENT_CODE) = pDataReturn(7)
      pData(CN_RENTER_PARENT_NAME) = pDataReturn(8)
      pData(CN_RENTER_ORG_CENTER) = pDataReturn(9)
      pData(CN_RENTER_ORDER) = pDataReturn(10)
      pData(CN_RENTER_ORG_TYPE_CODE) = pDataReturn(11)
      pData(CN_RENTER_ORG_TYPE_NAME) = pDataReturn(12)
  
      pData(CN_RENTER_TAX_ID) = pDataReturn(13)
  
      pData(CN_RENTER_CARD_ID) = pDataReturn(14)
      pData(CN_RENTER_TITLE_NAME) = pDataReturn(15)
      pData(CN_RENTER_FIRST_NAME) = pDataReturn(16)
      pData(CN_RENTER_LAST_NAME) = pDataReturn(17)
      pData(CN_RENTER_WEBSITE) = pDataReturn(18)
      pData(CN_RENTER_MOBILE) = pDataReturn(19)
  
      pData(CN_RECEIPT_ADDR1) = pDataReturn(20)
      pData(CN_RECEIPT_ADDR2) = pDataReturn(21)
      pData(CN_RECEIPT_PRV_ID) = pDataReturn(22)
      pData(CN_RECEIPT_PRV_NAME) = pDataReturn(23)
  
  
      pData(CN_RECEIPT_POSTCODE) = pDataReturn(24)
      pData(CN_RECEIPT_TEL) = pDataReturn(25)
      pData(CN_RECEIPT_FAX) = pDataReturn(26)
  
      pData(CN_DOC_ADDR1) = pDataReturn(27)
      pData(CN_DOC_ADDR2) = pDataReturn(28)
      pData(CN_DOC_PRV_ID) = pDataReturn(29)
      pData(CN_DOC_PRV_NAME) = pDataReturn(30)
      pData(CN_DOC_POSTCODE) = pDataReturn(31)
      pData(CN_DOC_TEL) = pDataReturn(32)
      pData(CN_DOC_FAX) = pDataReturn(33)
  
      pData(CN_CON_CARD_ID) = pDataReturn(34)
      pData(CN_CON_TITLE_NAME) = pDataReturn(35)
      pData(CN_CON_FIRST_NAME) = pDataReturn(36)
      pData(CN_CON_LAST_NAME) = pDataReturn(37)
      pData(CN_CON_ADDR1) = pDataReturn(38)
      pData(CN_CON_ADDR2) = pDataReturn(39)
  
      pData(CN_CON_PRV_ID) = pDataReturn(40)
      pData(CN_CON_PRV_NAME) = pDataReturn(41)
      pData(CN_CON_POSTCODE) = pDataReturn(42)
      pData(CN_CON_TEL) = pDataReturn(43)
      pData(CN_CON_FAX) = pDataReturn(44)
      pData(CN_CON_MOBILE) = pDataReturn(45)
      pData(CN_CON_EMAIL) = pDataReturn(46)
  
      pData(CN_REMARK) = pDataReturn(47)
      pData(CN_STATUS) = pDataReturn(48)
      pData(CN_CREATE_USER) = pDataReturn(49)
      pData(CN_CREATE_DATETIME) = pDataReturn(50)
      pData(CN_UPDATE_USER) = pDataReturn(51)
      pData(CN_UPDATE_DATETIME) = pDataReturn(52)
   
      mArray.Add (pData)
      
      On Error Resume Next
      Set cnode = Nothing
      
      Set cnode = tvRenter.Nodes("ID" & pData(CN_RENTER_ID))
      
      If Err.Number > 0 Then
         If pData(CN_RENTER_PARENT_ID) = "" Then
            Set cnode = tvRenter.Nodes.Add(, , "ID" & pData(CN_RENTER_ID), pData(CN_RENTER_FIRST_NAME))
         Else
            Set cnode = tvRenter.Nodes.Add("ID" & pData(CN_RENTER_PARENT_ID), tvwChild, "ID" & pData(CN_RENTER_ID), pData(CN_RENTER_FIRST_NAME))
         End If
      Else
         cnode.Text = pData(CN_RENTER_FIRST_NAME)
         If Len(pData(CN_RENTER_PARENT_ID)) > 0 Then
            If mArray(cnode.Parent.tag, CN_RENTER_ID) <> pData(CN_RENTER_PARENT_ID) Then
               tvRenter.Nodes.Remove (cnode.Index)
               Set cnode = tvRenter.Nodes.Add("ID" & pData(CN_RENTER_PARENT_ID), tvwChild, "ID" & pData(CN_RENTER_ID), pData(CN_RENTER_FIRST_NAME))
            End If
         End If
      End If
      cnode.tag = i + 1
      
      'If m_sCurNode = arr(CN_ORG_CODE) & arr(CN_ORG_SUBCODE) Then
      If m_sCurNode = pData(CN_RENTER_ID) Then
         Set xnode = cnode
      End If
   Next i
   
   'Delete Mark Delete
   For Each cnode In tvRenter.Nodes
      If cnode.tag = -1 Then
         tvRenter.Nodes.Remove (cnode.Index)
      End If
   Next cnode
   
   If Not (xnode Is Nothing) Then
      xnode.EnsureVisible
      xnode.Selected = True
      xnode.Expanded = m_isExpanded
   End If
   If Not (tvRenter.SelectedItem Is Nothing) Then
      Refresh_Info val(tvRenter.SelectedItem.tag)
   End If
   'g_LkOrg.RefreshData
   List_Renter = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "List_Renter")
   Err.Raise gErrhandler.LastErrNo, "List_Renter", gErrhandler.LastErrMsg
End Function

Private Sub tvRenter_NodeClick(ByVal Node As MSComctlLib.Node)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mNodeTag = Node.tag
   Refresh_Info val(mNodeTag)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tvRenter_NodeClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Refresh_Info(ByVal row As Long)
On Error GoTo ErrHandle
Dim temp As String
Dim sConCardID As String
Dim pTmp1 As String
Dim i As Long
   mRenterID = mArray(row, CN_RENTER_ID)
   mRenterCode = mArray(row, CN_RENTER_CODE)
   mTmpRenterID = mArray(row, CN_RENTER_ID)
   mRenterName = mArray(row, CN_RENTER_FIRST_NAME)
   mRenterDohLevelName = mArray(row, CN_RENTER_DOH_LEVEL_DESC)
   
   If mRenterCode = CONST_RENTER_CODE_MASTER Then
      ' กรมทางหลวง
      mRenterParentName = CONST_RENTER_NAME_MASTER
   Else
      mRenterParentName = mArray(row, CN_RENTER_PARENT_NAME)
   End If
   'mStartDate = mArray(Row, CN_CREATE_DATETIME)
   mRemark = mArray(row, CN_REMARK)
   
   
   ' *** Tab1
   txtRenterCode.Text = mArray(row, CN_RENTER_CODE)
   txtRenterTaxID.Text = mArray(row, CN_RENTER_TAX_ID)
   txtRenterName.Text = mArray(row, CN_RENTER_FIRST_NAME)
   txtRenterDohLevel.Text = mArray(row, CN_RENTER_DOH_LEVEL_DESC)
   txtRenterParentName.Text = mArray(row, CN_RENTER_PARENT_NAME)
   
   
   mRenterOrgCenter = mArray(row, CN_RENTER_ORG_CENTER)
   If mRenterOrgCenter = gOrgCenter.Org_Center_Y_Code Then
      cboRenterOrgCenter.Text = gOrgCenter.Org_Center_Y_Name
      cboRenterOrgCenter.listindex = 0
   Else
      cboRenterOrgCenter.Text = gOrgCenter.Org_Center_N_Name
      cboRenterOrgCenter.listindex = 1
   End If
   
   mRenterOrgTypeCode = mArray(row, CN_RENTER_ORG_TYPE_CODE)
   mRenterOrgCenterName = mArray(row, CN_RENTER_ORG_TYPE_NAME)
   
   
   txtRenterWebsite.Text = mArray(row, CN_RENTER_WEBSITE)
   txtRemark.Text = mArray(row, CN_REMARK)
   If ACTIVE_CODE = mArray(row, CN_STATUS) Then
      chkStatus.value = Checked
   Else
      chkStatus.value = Unchecked
   End If
   
   mRenterParentID = mArray(row, CN_RENTER_PARENT_ID)
   If mRenterParentID = "" Then
      mRenterParentID = mArray(row, CN_RENTER_ID)
   End If
   mRenterDohLevelID = mArray(row, CN_RENTER_DOH_LEVEL)
   
   ' *** Tab 2
   txtReceiptAddr1.Text = mArray(row, CN_RECEIPT_ADDR1)
   txtReceiptAddr2.Text = mArray(row, CN_RECEIPT_ADDR2)
   cboReceiptPrv.Text = mArray(row, CN_RECEIPT_PRV_NAME)

   txtReceiptPostcode.Text = mArray(row, CN_RECEIPT_POSTCODE)
   txtReceiptTel.Text = mArray(row, CN_RECEIPT_TEL)
   txtReceiptFax.Text = mArray(row, CN_RECEIPT_FAX)
   mReceiptPrvID = mArray(row, CN_RECEIPT_PRV_ID)
   mReceiptPrvName = mArray(row, CN_RECEIPT_PRV_NAME)
   
   If Trim$(cboReceiptPrv.Text) <> "" Then
      For i = 0 To mReceiptCount
         pTmp1 = mReceiptPrv(i, 0)
         If mReceiptPrvID = pTmp1 Then
            cboReceiptPrv.listindex = i
            Exit For
         End If
      Next i
   End If
   
   
   ' *** Tab 3
   txtDocAddr1.Text = mArray(row, CN_DOC_ADDR1)
   txtDocAddr2.Text = mArray(row, CN_DOC_ADDR2)
   cboDocPrv.Text = mArray(row, CN_DOC_PRV_NAME)
   txtDocPostcode.Text = mArray(row, CN_DOC_POSTCODE)
   txtDocTel.Text = mArray(row, CN_DOC_TEL)
   txtDocFax.Text = mArray(row, CN_DOC_FAX)
   mDocPrvID = mArray(row, CN_DOC_PRV_ID)
   mDocPrvName = mArray(row, CN_DOC_PRV_NAME)
   
   If Trim$(cboDocPrv.Text) <> "" Then
      For i = 0 To mDocCount
         pTmp1 = mDocPrv(i, 0)
         If mDocPrvID = pTmp1 Then
            cboDocPrv.listindex = i
            Exit For
         End If
      Next i
   End If
   
   ' *** Tab 4
   sConCardID = mArray(row, CN_CON_CARD_ID)
   If sConCardID <> "" Then
      sConCardID = FormatCardId(sConCardID)
      MaskEdBox1.Text = sConCardID
   Else
      MaskEdBox1.Text = gConstCardIDFormat
   End If
   
   
   txtConTitleName.Text = mArray(row, CN_CON_TITLE_NAME)
   txtConFirstName.Text = mArray(row, CN_CON_FIRST_NAME)
   txtConLastName.Text = mArray(row, CN_CON_LAST_NAME)
   txtConAddr1.Text = mArray(row, CN_CON_ADDR1)
   txtConAddr2.Text = mArray(row, CN_CON_ADDR2)
   cboConPrv.Text = mArray(row, CN_CON_PRV_NAME)
   txtConPostcode.Text = mArray(row, CN_CON_POSTCODE)
   txtConTel.Text = mArray(row, CN_CON_TEL)
   txtConMobile.Text = mArray(row, CN_CON_MOBILE)
   txtConFax.Text = mArray(row, CN_CON_FAX)
   txtConEmail.Text = mArray(row, CN_CON_EMAIL)
   mConPrvID = mArray(row, CN_CON_PRV_ID)
   mConPrvName = mArray(row, CN_CON_PRV_NAME)
   
   If Trim$(cboConPrv.Text) <> "" Then
      For i = 0 To mConCount
         pTmp1 = mConPrv(i, 0)
         If mConPrvID = pTmp1 Then
            cboConPrv.listindex = i
            Exit For
         End If
      Next i
   End If
   
   m_sCurNode = mArray(row, CN_RENTER_ID)
   
   txtCreateUser.Text = mArray(row, CN_CREATE_USER)
   txtCreateDate.Text = UserDateToThai(mArray(row, CN_CREATE_DATETIME))
   txtUpdateUser.Text = mArray(row, CN_UPDATE_USER)
   txtUpdateDate.Text = UserDateToThai(mArray(row, CN_UPDATE_DATETIME))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh_Info")
   Err.Raise gErrhandler.LastErrNo, "Refresh_Info", gErrhandler.LastErrMsg
End Sub


Private Sub SetCombo()
On Error GoTo ErrHandle

   If Not modCombo.LoadDataCboRenterOrgCenter(cboRenterOrgCenter, mOrgCenter()) Then GoTo BEFORE_EXIT
   
   If Not modCombo.LoadDataCboProvince(cboReceiptPrv, mReceiptPrv(), True, mReceiptCount) Then GoTo BEFORE_EXIT
   If Not modCombo.LoadDataCboProvince(cboDocPrv, mDocPrv(), True, mDocCount) Then GoTo BEFORE_EXIT
   If Not modCombo.LoadDataCboProvince(cboConPrv, mConPrv(), True, mConCount) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCombo")
   Err.Raise gErrhandler.LastErrNo, "SetCombo", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
          obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.Text = ""
         obj.listindex = -1
      End If
'      If TypeOf obj Is MaskEdBox Then
'         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
'            obj.Text = "__/__/____"
'         End If
'      End If
   Next
   
   mRenterID = ""
   mReceiptPrvID = ""
   mReceiptPrvName = ""
   mDocPrvID = ""
   mDocPrvName = ""
   mConPrvID = ""
   mConPrvName = ""
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeLocal(pMode As Enum_ScrMode)
On Error GoTo ErrHandle
   If pMode = Add Then
      chkStatus.value = Checked
      mStatus = ACTIVE_CODE
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeLocal")
   Err.Raise gErrhandler.LastErrNo, "SetModeLocal", gErrhandler.LastErrMsg
End Sub


Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode = initial
   'Call SetButton(iMode)
   Call SetMode(Me, iMode)
   Call SetModeLocal(iMode)
   Call ClearField
   mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
   
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

'Dim sRATE_DRV_ID As String: Dim sEFF_DATE As String

DeleteData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RENTER_ID", mRenterID) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_DelRenter", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Delete Data Complete
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub SetButtonDetail()
On Error GoTo ErrHandle
Dim obj As control
            

If iMode = Add Then

' Tab1
   txtRenterCode.Enabled = True
   txtRenterTaxID.Enabled = True
   txtRenterName.Enabled = True
   cboRenterOrgCenter.Enabled = True
   txtRenterWebsite.Enabled = True
   txtRemark.Enabled = True
   chkStatus.Enabled = True
   
' Tab2
   txtReceiptAddr1.Enabled = True
   txtReceiptAddr2.Enabled = True
   cboReceiptPrv.Enabled = True
   txtReceiptPostcode.Enabled = True
   txtReceiptTel.Enabled = True
   txtReceiptFax.Enabled = True
   
'Tab3
   chkCopyReceiptForDoc.Enabled = True
   txtDocAddr1.Enabled = True
   txtDocAddr2.Enabled = True
   cboDocPrv.Enabled = True
   txtDocPostcode.Enabled = True
   txtDocTel.Enabled = True
   txtDocFax.Enabled = True

'Tab4
   chkCopyReceiptForCon.Enabled = True
   MaskEdBox1.Enabled = True
   txtConTitleName.Enabled = True
   txtConFirstName.Enabled = True
   txtConLastName.Enabled = True
   txtConAddr1.Enabled = True
   txtConAddr2.Enabled = True
   cboConPrv.Enabled = True
   txtConPostcode.Enabled = True
   txtConTel.Enabled = True
   txtConFax.Enabled = True
   txtConMobile.Enabled = True
   txtConEmail.Enabled = True
   
   cmdSort.Visible = False
   cmdChange.Visible = False
   cmdHistory.Visible = False
   cmdCancel.Visible = True
   
ElseIf iMode = edit Then

   cmdSort.Visible = False
   cmdChange.Visible = False
   cmdHistory.Visible = False
   cmdCancel.Visible = True


' Tab1
   txtRenterCode.Enabled = True
   txtRenterTaxID.Enabled = True
   txtRenterName.Enabled = True
   cboRenterOrgCenter.Enabled = True
   txtRenterWebsite.Enabled = True
   txtRemark.Enabled = True
   chkStatus.Enabled = True
   
' Tab2
   txtReceiptAddr1.Enabled = True
   txtReceiptAddr2.Enabled = True
   cboReceiptPrv.Enabled = True
   txtReceiptPostcode.Enabled = True
   txtReceiptTel.Enabled = True
   txtReceiptFax.Enabled = True
   
'Tab3
   chkCopyReceiptForDoc.Enabled = True
   txtDocAddr1.Enabled = True
   txtDocAddr2.Enabled = True
   cboDocPrv.Enabled = True
   txtDocPostcode.Enabled = True
   txtDocTel.Enabled = True
   txtDocFax.Enabled = True

'Tab4
   chkCopyReceiptForCon.Enabled = True
   MaskEdBox1.Enabled = True
   txtConTitleName.Enabled = True
   txtConFirstName.Enabled = True
   txtConLastName.Enabled = True
   txtConAddr1.Enabled = True
   txtConAddr2.Enabled = True
   cboConPrv.Enabled = True
   txtConPostcode.Enabled = True
   txtConTel.Enabled = True
   txtConFax.Enabled = True
   txtConMobile.Enabled = True
   txtConEmail.Enabled = True
   

   
Else

' Tab1
   txtRenterCode.Enabled = False
   txtRenterTaxID.Enabled = False
   txtRenterName.Enabled = False
   cboRenterOrgCenter.Enabled = False
   txtRenterWebsite.Enabled = False
   txtRemark.Enabled = False
   chkStatus.Enabled = False
   
' Tab2
   txtReceiptAddr1.Enabled = False
   txtReceiptAddr2.Enabled = False
   cboReceiptPrv.Enabled = False
   txtReceiptPostcode.Enabled = False
   txtReceiptTel.Enabled = False
   txtReceiptFax.Enabled = False
   
'Tab3
   chkCopyReceiptForDoc.Enabled = False
   txtDocAddr1.Enabled = False
   txtDocAddr2.Enabled = False
   cboDocPrv.Enabled = False
   txtDocPostcode.Enabled = False
   txtDocTel.Enabled = False
   txtDocFax.Enabled = False

'Tab4
   chkCopyReceiptForCon.Enabled = False
   MaskEdBox1.Enabled = False
   txtConTitleName.Enabled = False
   txtConFirstName.Enabled = False
   txtConLastName.Enabled = False
   txtConAddr1.Enabled = False
   txtConAddr2.Enabled = False
   cboConPrv.Enabled = False
   txtConPostcode.Enabled = False
   txtConTel.Enabled = False
   txtConFax.Enabled = False
   txtConMobile.Enabled = False
   txtConEmail.Enabled = False

   cmdSort.Visible = True
   cmdChange.Visible = True
   cmdHistory.Visible = True
   cmdCancel.Visible = False

End If

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButtonDetail", gErrhandler.LastErrMsg
End Sub


Private Sub manageButtonHead(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim i As Long

   If sMode = Add Or sMode = edit Then
      If sMode = Add Then
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
      Else
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
      End If
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdPrint.Visible = False
      cmdPrint.Enabled = False
      cmdSort.Visible = False
      cmdSort.Enabled = False
      cmdChange.Visible = False
      cmdChange.Enabled = False
      cmdHistory.Visible = False
      cmdHistory.Enabled = False
      cmdExit.Visible = False
      cmdExit.Enabled = False
      
      cmdSave.Visible = True
      cmdSave.Enabled = True
      cmdCancel.Visible = True
      cmdCancel.Enabled = True
      
   ElseIf sMode = initial Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Visible = False
      cmdEdit.Enabled = False
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdPrint.Visible = False
      cmdPrint.Enabled = False
      cmdSort.Visible = False
      cmdSort.Enabled = False
      cmdChange.Visible = False
      cmdChange.Enabled = False
      cmdHistory.Visible = False
      cmdHistory.Enabled = False
      cmdExit.Visible = True
      cmdExit.Enabled = True
      
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      
   ElseIf sMode = Ready Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Visible = True
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Visible = True
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdPrint.Visible = True
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdSort.Visible = True
      cmdSort.Enabled = cBoolTag(cmdSort.tag)
      cmdChange.Visible = True
      cmdChange.Enabled = cBoolTag(cmdChange.tag)
      cmdHistory.Visible = True
      cmdHistory.Enabled = cBoolTag(cmdHistory.tag)
      cmdExit.Visible = True
      cmdExit.Enabled = True
      
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      
   Else

   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButtonHead")
   Err.Raise gErrhandler.LastErrNo, "manageButtonHead", gErrhandler.LastErrMsg
End Sub

