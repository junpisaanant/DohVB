VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS401 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7455
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12165
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7455
   ScaleWidth      =   12165
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cndDownload 
      Caption         =   "ตัวอย่างไฟล์"
      Height          =   375
      Left            =   6680
      TabIndex        =   85
      Top             =   6735
      Width           =   1300
   End
   Begin VB.Frame fraDetail 
      BackColor       =   &H00E8EFE0&
      Height          =   1800
      Left            =   90
      TabIndex        =   31
      Top             =   4410
      Width           =   11505
      Begin EMS.SmartTextBox txtOffEqMakeName 
         Height          =   315
         Left            =   6950
         TabIndex        =   83
         TabStop         =   0   'False
         Top             =   585
         Width           =   2150
         _ExtentX        =   3784
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         Enabled         =   0   'False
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
      Begin VB.CommandButton cmdOffEqMake 
         Caption         =   "..."
         Height          =   315
         Left            =   6550
         Style           =   1  'Graphical
         TabIndex        =   82
         TabStop         =   0   'False
         Top             =   585
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOffEqMakeCode 
         Height          =   315
         Left            =   5880
         TabIndex        =   81
         Top             =   585
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   5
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
      Begin VB.CommandButton cmdAssetOffEq 
         Caption         =   "..."
         Height          =   315
         Left            =   2265
         Style           =   1  'Graphical
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   210
         Width           =   375
      End
      Begin VB.CommandButton cmdDeleteItem 
         Caption         =   "ลบรายการ"
         Height          =   315
         Left            =   9435
         TabIndex        =   33
         Top             =   960
         Width           =   1905
      End
      Begin VB.CommandButton cmdDefineOffEqNo 
         Caption         =   "กำหนดหมายเลขครุภัณฑ์"
         Height          =   315
         Left            =   9435
         TabIndex        =   32
         Top             =   1335
         Width           =   1905
      End
      Begin EMS.SmartTextBox txtOffEqTypeCode 
         Height          =   315
         Left            =   1575
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   585
         Width           =   660
         _ExtentX        =   1164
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
      Begin EMS.SmartTextBox txtOffEqTypeName 
         Height          =   315
         Left            =   2295
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   585
         Width           =   2865
         _ExtentX        =   5054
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
      Begin EMS.SmartTextBox txtOffEqUsefulLife 
         Height          =   315
         Left            =   1560
         TabIndex        =   38
         Top             =   1350
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtPrice 
         Height          =   315
         Left            =   5160
         TabIndex        =   39
         Top             =   1350
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtQuantity 
         Height          =   315
         Left            =   3000
         TabIndex        =   40
         Top             =   1350
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtAssetOffEqCode 
         Height          =   315
         Left            =   1575
         TabIndex        =   49
         Top             =   210
         Width           =   660
         _ExtentX        =   1164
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
      Begin EMS.SmartTextBox txtAssetOffEqName 
         Height          =   315
         Left            =   2670
         TabIndex        =   50
         TabStop         =   0   'False
         Top             =   210
         Width           =   6420
         _ExtentX        =   11324
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdEditItem 
         Caption         =   "แก้ไขรายการ"
         Height          =   315
         Left            =   9435
         TabIndex        =   34
         Top             =   585
         Width           =   1905
      End
      Begin VB.CommandButton cmdCancelItem 
         Caption         =   "ยกเลิกรายการ"
         Height          =   315
         Left            =   9435
         TabIndex        =   52
         Top             =   945
         Width           =   1905
      End
      Begin VB.CommandButton cmdAddItem 
         Caption         =   "เพิ่มรายการ"
         Height          =   315
         Left            =   9435
         TabIndex        =   35
         Top             =   210
         Width           =   1905
      End
      Begin VB.CommandButton cmdSaveItem 
         Caption         =   "บันทึกรายการ"
         Height          =   315
         Left            =   9435
         TabIndex        =   51
         Top             =   570
         Width           =   1905
      End
      Begin EMS.SmartTextBox txtUnitShortName 
         Height          =   315
         Left            =   7890
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   1350
         Width           =   1200
         _ExtentX        =   2117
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
      Begin EMS.SmartTextBox txtProperty 
         Height          =   315
         Left            =   1560
         TabIndex        =   55
         Top             =   960
         Width           =   3600
         _ExtentX        =   6350
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtModel 
         Height          =   315
         Left            =   5880
         TabIndex        =   57
         Top             =   960
         Width           =   3210
         _ExtentX        =   5662
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.Label lblOffEqMake 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ"
         Height          =   195
         Left            =   5520
         TabIndex        =   80
         Top             =   645
         Width           =   300
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่นแบบ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5280
         TabIndex        =   58
         Top             =   1020
         Width           =   540
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         BackStyle       =   0  'Transparent
         Caption         =   "ลักษณะ/คุณสมบัติ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   270
         TabIndex        =   56
         Top             =   1020
         Width           =   1245
      End
      Begin VB.Label lblUnitShortName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยนับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7170
         TabIndex        =   54
         Top             =   1410
         Width           =   645
      End
      Begin VB.Label lblOffEqType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   90
         TabIndex        =   45
         Top             =   645
         Width           =   1395
      End
      Begin VB.Label lblAssetOffEq 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         BackStyle       =   0  'Transparent
         Caption         =   "ครุภัณฑ์สำนักงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   285
         TabIndex        =   44
         Top             =   270
         Width           =   1215
      End
      Begin VB.Label lblOffEqUsefulLife 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         BackStyle       =   0  'Transparent
         Caption         =   "อายุการใช้งาน (ปี)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   255
         TabIndex        =   43
         Top             =   1410
         Width           =   1245
      End
      Begin VB.Label lblPrice 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาต่อหน่วย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4125
         TabIndex        =   42
         Top             =   1410
         Width           =   960
      End
      Begin VB.Label lblQuantity 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2430
         TabIndex        =   41
         Top             =   1410
         Width           =   495
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   11
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraHeader 
         BackColor       =   &H00FFFFFF&
         Height          =   2910
         Left            =   90
         TabIndex        =   17
         Top             =   135
         Width           =   11535
         Begin VB.CommandButton cmdF1281 
            Caption         =   "พ. 1-28/1"
            Height          =   315
            Left            =   4640
            TabIndex        =   84
            Top             =   195
            Width           =   855
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame2"
            Height          =   375
            Left            =   690
            TabIndex        =   71
            Top             =   2100
            Width           =   9795
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "อื่นๆ"
               Height          =   255
               Index           =   5
               Left            =   8340
               TabIndex        =   78
               Top             =   60
               Width           =   825
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "รับบริจาค"
               Height          =   255
               Index           =   4
               Left            =   6990
               TabIndex        =   77
               Top             =   60
               Width           =   1185
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "วิธีพิเศษ"
               Height          =   255
               Index           =   3
               Left            =   5670
               TabIndex        =   76
               Top             =   60
               Width           =   1185
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ประกวดราคา"
               Height          =   255
               Index           =   2
               Left            =   4140
               TabIndex        =   75
               Top             =   60
               Width           =   1455
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "สอบราคา"
               Height          =   255
               Index           =   1
               Left            =   2880
               TabIndex        =   74
               Top             =   60
               Width           =   1185
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ตกลงราคา"
               Height          =   255
               Index           =   0
               Left            =   1560
               TabIndex        =   73
               Top             =   60
               Width           =   1185
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "วิธีการได้มา"
               Height          =   195
               Left            =   570
               TabIndex        =   72
               Top             =   90
               Width           =   825
            End
         End
         Begin VB.Frame Frame1 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame1"
            Height          =   405
            Left            =   690
            TabIndex        =   65
            Top             =   1680
            Width           =   8145
            Begin VB.OptionButton optBudgetType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "อื่นๆ"
               Height          =   285
               Index           =   3
               Left            =   7230
               TabIndex        =   70
               Top             =   60
               Width           =   945
            End
            Begin VB.OptionButton optBudgetType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เงินบริจาค/เงินช่วยเหลือ"
               Height          =   285
               Index           =   2
               Left            =   4920
               TabIndex        =   69
               Top             =   60
               Width           =   2115
            End
            Begin VB.OptionButton optBudgetType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เงินนอกงบประมาณ"
               Height          =   285
               Index           =   1
               Left            =   3090
               TabIndex        =   68
               Top             =   60
               Width           =   1725
            End
            Begin VB.OptionButton optBudgetType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เงินงบประมาณ"
               Height          =   285
               Index           =   0
               Left            =   1530
               TabIndex        =   67
               Top             =   60
               Width           =   1485
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "ประเภทเงิน"
               Height          =   195
               Left            =   590
               TabIndex        =   66
               Top             =   105
               Width           =   825
            End
         End
         Begin EMS.SmartTextBox txtSellerName 
            Height          =   315
            Left            =   2250
            TabIndex        =   59
            Top             =   950
            Width           =   3555
            _ExtentX        =   6271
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
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   315
            Left            =   4170
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   195
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   10215
            Style           =   1  'Graphical
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   195
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   7680
            Style           =   1  'Graphical
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   195
            Width           =   375
         End
         Begin VB.ComboBox cboDocType 
            Height          =   315
            ItemData        =   "frmACCS401.frx":0000
            Left            =   2250
            List            =   "frmACCS401.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   570
            Width           =   5835
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   2250
            TabIndex        =   21
            Top             =   195
            Width           =   1890
            _ExtentX        =   3334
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   6555
            TabIndex        =   23
            Top             =   195
            Width           =   1095
            _ExtentX        =   1931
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
            Left            =   9090
            TabIndex        =   26
            Top             =   195
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2250
            TabIndex        =   28
            Top             =   2490
            Width           =   8220
            _ExtentX        =   14499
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
         Begin EMS.SmartTextBox txtSellerAddress 
            Height          =   315
            Left            =   6570
            TabIndex        =   61
            Top             =   950
            Width           =   3555
            _ExtentX        =   6271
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
         Begin EMS.SmartTextBox txtSellerTelNo 
            Height          =   315
            Left            =   2250
            TabIndex        =   63
            Top             =   1340
            Width           =   1935
            _ExtentX        =   3413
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
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยังไม่กำหนดหมายเลขครุภัณฑ์"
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
            Height          =   240
            Left            =   8940
            TabIndex        =   86
            Top             =   1377
            Width           =   2355
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "โทร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1860
            TabIndex        =   64
            Top             =   1400
            Width           =   270
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ที่อยู่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6060
            TabIndex        =   62
            Top             =   1010
            Width           =   300
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ขาย/ผู้รับจ้าง/ผู้บริจาค"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   300
            TabIndex        =   60
            Top             =   1010
            Width           =   1830
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1485
            TabIndex        =   29
            Top             =   2550
            Width           =   675
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ตรวจรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   8130
            TabIndex        =   27
            Top             =   255
            Width           =   885
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   5640
            TabIndex        =   24
            Top             =   255
            Width           =   840
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เอกสาร"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   1245
            TabIndex        =   20
            Top             =   255
            Width           =   885
         End
         Begin VB.Label lblDocType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1050
            TabIndex        =   19
            Top             =   630
            Width           =   1080
         End
      End
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   12
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   570
            TabIndex        =   0
            TabStop         =   0   'False
            Top             =   135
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
         Begin EMS.SmartTextBox txtCreateDatetime 
            Height          =   315
            Left            =   3390
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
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
            Left            =   6300
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   135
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
         Begin EMS.SmartTextBox txtUpdateDatetime 
            Height          =   315
            Left            =   9420
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5580
            TabIndex        =   16
            Top             =   180
            Width           =   675
         End
         Begin VB.Label lblUpdateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8460
            TabIndex        =   15
            Top             =   180
            Width           =   885
         End
         Begin VB.Label lblCreateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2700
            TabIndex        =   14
            Top             =   180
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   13
            Top             =   180
            Width           =   435
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1275
         Left            =   90
         TabIndex        =   47
         Top             =   3120
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   2249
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
         FormatStyle(1)  =   "frmACCS401.frx":0004
         FormatStyle(2)  =   "frmACCS401.frx":0160
         FormatStyle(3)  =   "frmACCS401.frx":0210
         FormatStyle(4)  =   "frmACCS401.frx":02C4
         FormatStyle(5)  =   "frmACCS401.frx":039C
         FormatStyle(6)  =   "frmACCS401.frx":0454
         FormatStyle(7)  =   "frmACCS401.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmACCS401.frx":0554
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3990
      TabIndex        =   7
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9080
      TabIndex        =   8
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2660
      TabIndex        =   6
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1330
      TabIndex        =   5
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10415
      TabIndex        =   10
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10415
      TabIndex        =   9
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   5320
      TabIndex        =   46
      Top             =   6735
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancelConfirm 
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Left            =   5320
      TabIndex        =   79
      Top             =   6735
      Width           =   1300
   End
End
Attribute VB_Name = "frmACCS401"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS401"
Private Const SCREEN_ID = "ACCS401"
Private Const TITLE_NAME = "ลงทะเบียนคุมสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"

Private Enum GCOL
   C_SEQUENCE
   C_OFF_EQ_TYPE_NAME
   C_ASSET_OFF_EQ_NAME
   C_OFF_EQ_USEFUL_LIFE
   C_QUANTITY
   C_UNIT_NAME
   C_PRICE
   C_UNDEFINE_QUANTITY
   C_REG_OFF_EQ_DOC_D_ID
   C_ASSET_OFF_EQ_ID
   C_UNIT_ID
   C_ASSET_OFF_EQ_CODE
   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_MODEL
   C_OFF_EQ_MAKE_CODE
   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_NAME
   C_ORDER_DETAIL
   C_KEY
   C_COUNT
End Enum

Private Enum GCOL_2
   C_2_SEQUENCE
   C_2_OFF_EQ_TYPE_CODE
   C_2_OFF_EQ_NO
   C_2_RUNNING_NO
   C_2_YEAR
   C_2_OFF_EQ_ID
   C_2_COUNT
End Enum


Private Enum MAKE_COL
   COL_SEQ
   COL_OFF_EQ_CODE
   COL_OFF_EQ_NAME
   COL_USE_FLAG
   COL_REMARK
   
   'hide
   
   COL_OFF_EQ_ID
   COL_CREATE_USER
   COL_CREATE_DATETIME
   COL_UPDATE_USER
   COL_UPDATE_DATETIME
   COL_COUNT1
End Enum


Private Enum DATA_F128_1
   COL_SEQ
   COL_ORG
   COL_DOC_TYPE
   COL_F128_1_NO
   COL_REC_PERIOD_NO
   COL_RECEIVE_DATE
   COL_REF_DOC_NO
   COL_REF_DOC_DATE
   COL_RECEIVE_METHOD
   COL_SELLER
   'hide
   COL_F128_1_ID
   COL_ORG_ID
   COL_F128_ID
   COL_F109_ID
   COL_ORG_CODE
   COL_SUBCODE
   COL_ORG_NAME
   COL_BUDGET_TYPE
   COL_SELLER_NAME
   COL_SELLER_ADDRESS
   COL_SELLER_TEL_NO
   COL_COUNT
End Enum


Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mCArrayOffEq As CgrdArray
Private mOffEqCollection As Collection

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode

Private Const CA_DOC_DATE As Integer = 0
Private Const CA_RECEIVE_DATE As Integer = 1

Private Const CBO_DOC_TYPE_01 As Integer = 0
Private Const CBO_DOC_TYPE_02 As Integer = 1
Private Const CBO_DOC_TYPE_03 As Integer = 2

Private Const DOC_STATUS_O As String = "O"
Private Const DOC_STATUS_C As String = "C"

Private Const SVO_OFF_EQ As String = "O"

Private Const SERVICE_OPTION As String = "O"

Private Const FIELD_DOC_NO As String = "DOC_NO"

Private mRegOffEqDocID As String
Private mRegOffEqDocDID As String
Private mAssetOffEqID As String
Private mDocStatus As String
Private mTmpDocNo As String
Private mKeyCount As Integer
Private mBudgetType As String
Private mReceiveMethod As String
Private mTermsStatus As String

Private Sub cmdCancelConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ยืนยันการยกเลิกลงทะเบียนคุมสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   '
   'Call service to cancel confirm
   '
   If Not CancelConfirmRegAssetDoc Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetRegOfficeEquipDoc Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelConfirm_Click")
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

Private Sub cmdOffEqMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmACCS436
Set frm = New frmACCS436
   frm.DataGroup = "O"
   frm.show vbModal
   
   
   If frm.Choose Then
      txtOffEqMakeCode.Text = frm.OffMakeCode
      txtOffEqMakeCode.tag = frm.OffMakeID
      txtOffEqMakeName.Text = frm.OffMakeName
   End If
   
   
   Call Unload(frm)
   Set frm = Nothing
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOffEqMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cndDownload_Click()
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Dim frm As frmACCS401_2
   Dim fName As String
   Dim fPath As String
   Set frm = New frmACCS401_2
   
   Set mSmtis = New clsSmtis
   
   frm.ENABLE_CHKBOX = False
   frm.fromSCREEN = SCREEN_ID
   Load frm
   frm.show vbModal
   If Not frm.isConFirm Then GoTo BEFORE_EXIT
   If Not frm.isChkBox Then GoTo BEFORE_EXIT
   
   fPath = Mid$(frm.FileName, 1, InStrRev(frm.FileName, "\"))
   fName = Mid$(frm.FileName, InStrRev(frm.FileName, "\") + 1)

   If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Template) Then
      If Not mSmtis.RecvFile(frmGhost.SmarTISc1, fPath, fName, gTemplateFileIdOffEq) Then GoTo BEFORE_EXIT
      Call MsgBox(GetMsg(Export_Complete), vbInformation)
      Call mSmtis.DisConnect(frmGhost.SmarTISc1)
   End If
   
BEFORE_EXIT:
   Set mSmtis = Nothing
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cndDownload_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.cStatusBar1.FormNo = Me.tag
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   Call ClearData
   
   mMainMode = Add
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtDocNo.Enabled And txtDocNo.Visible Then
      txtDocNo.SetFocus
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   
   mMainMode = Edit
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtDocNo.Enabled And txtDocNo.Visible Then
      txtDocNo.SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ลงทะเบียนคุมสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteRegOfficeEquipDoc Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SearchClick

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

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, "ยืนยันข้อมูลลงทะเบียนคุมสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ConfirmRegAssetDoc Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetRegOfficeEquipDoc Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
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
   
   If Not ValidateMainData Then
      GoTo BEFORE_EXIT
   End If

   Select Case mMainMode
      Case Add
         If Not InsertRegOfficeEquipDoc Then
            GoTo BEFORE_EXIT
         End If

      Case Edit
         If Not UpdateRegOfficeEquipDoc("1") Then
            GoTo BEFORE_EXIT
         End If

   End Select

   If Not GetRegOfficeEquipDoc Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mMainMode
      Case Add
         Call ClearData
         mMainMode = Initial
         mSubMode = Initial
         
      Case Edit
         txtDocNo.Text = mTmpDocNo
         Call ClearData(True)
         
         If Not GetRegOfficeEquipDoc Then
            GoTo BEFORE_EXIT
         End If
         
         mMainMode = Ready
         mSubMode = Initial
   End Select
   
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

Private Sub cmdAddItem_Click()
On Error GoTo ErrHandle
   
   Call ClearSubData
   
   mSubMode = Add
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtAssetOffEqCode.Enabled And txtAssetOffEqCode.Visible Then
      txtAssetOffEqCode.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditItem_Click()
On Error GoTo ErrHandle
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   If Format_Number(txtQuantity.Text, 0) <> mCArray(grdData.row, GCOL.C_QUANTITY) _
   Or txtOffEqTypeCode.Text <> mCArray(grdData.row, GCOL.C_OFF_EQ_TYPE_CODE) _
   Or txtAssetOffEqCode.Text <> mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_CODE) Then
      Set mCArrayOffEq = New CgrdArray
      Call mCArrayOffEq.init(GCOL_2.C_2_COUNT)
      mCArrayOffEq.Clear
      Call mOffEqCollection.Remove(mCArray(grdData.row, GCOL.C_KEY))
      Call mOffEqCollection.Add(mCArrayOffEq, mCArray(grdData.row, GCOL.C_KEY))
      
      mCArray(grdData.row, GCOL.C_UNDEFINE_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   End If
   mCArray(grdData.row, GCOL.C_OFF_EQ_TYPE_NAME) = txtOffEqTypeName.Text
   mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_NAME) = txtAssetOffEqName.Text
   mCArray(grdData.row, GCOL.C_OFF_EQ_USEFUL_LIFE) = Format_Number(txtOffEqUsefulLife.Text, 0)
   mCArray(grdData.row, GCOL.C_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   mCArray(grdData.row, GCOL.C_PRICE) = Format_Number(txtPrice.Text)
   mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_ID) = mAssetOffEqID
   mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_CODE) = txtAssetOffEqCode.Text
   mCArray(grdData.row, GCOL.C_OFF_EQ_TYPE_CODE) = txtOffEqTypeCode.Text
   mCArray(grdData.row, GCOL.C_OFF_EQ_PROPERTY) = txtProperty.Text
   mCArray(grdData.row, GCOL.C_OFF_EQ_MODEL) = txtModel.Text
   mCArray(grdData.row, GCOL.C_OFF_EQ_MAKE_CODE) = txtOffEqMakeCode.Text
   mCArray(grdData.row, GCOL.C_OFF_EQ_MAKE_ID) = txtOffEqMakeCode.tag
   mCArray(grdData.row, GCOL.C_OFF_EQ_MAKE_NAME) = txtOffEqMakeName.Text
   
   mCGridEx.RefreshRowIndex (grdData.row)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteItem_Click()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการสินทรัพย์ กลุ่มเครื่องใช้สำนักงาน"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Call mOffEqCollection.Remove(mCArray(grdData.row, GCOL.C_KEY))
   mCArray.Remove (grdData.row)
   
   If mCArray.ItemCount = 0 Then
      Call ClearSubData
   Else
      For i = 1 To mCArray.ItemCount
         mCArray(i, GCOL.C_SEQUENCE) = i
'         mCArray(i, GCOL.C_KEY) = i
      Next i
   End If
   
   mCGridEx.Rebind
   
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDefineOffEqNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frmDefine As frmACCS401_1
   Dim strData() As String
   Dim strOffEqNo1 As String
   Dim strOffEqNo2 As String
   Dim strOffEqNo3 As String
   Dim mUndefineQuantity As Integer
   
   Set frmDefine = New frmACCS401_1
   frmDefine.P_OFF_EQ_TYPE_CODE = mCArray(grdData.row, GCOL.C_OFF_EQ_TYPE_CODE)
   frmDefine.P_OFF_EQ_TYPE_NAME = mCArray(grdData.row, GCOL.C_OFF_EQ_TYPE_NAME)
   strOffEqNo1 = mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_CODE)
   strOffEqNo3 = right$(mskDate(1).Text, 2)
   frmDefine.P_QUANTITY = mCArray(grdData.row, GCOL.C_QUANTITY)
   mUndefineQuantity = mCArray(grdData.row, GCOL.C_UNDEFINE_QUANTITY)

'   Set mCArrayOffEq = mOffEqCollection(mCArray(grdData.row, GCOL.C_KEY))
   Call CloneCgrdArray(mCArrayOffEq, mOffEqCollection(mCArray(grdData.row, GCOL.C_KEY)))
   If mCArrayOffEq.ItemCount <> 0 Then
'      strData = Split(mCArrayOffEq(1, GCOL_2.C_2_OFF_EQ_NO), "-")
'      Select Case UBound(strData)
'         Case 0
'            strOffEqNo2 = strData(0)
'         Case 1
'            If Len(strData(0)) = 4 Then
'               strOffEqNo2 = strData(0)
'               strOffEqNo3 = strData(1)
'            Else
'               strOffEqNo1 = strData(0)
'               strOffEqNo2 = strData(1)
'            End If
'         Case 2
'            strOffEqNo1 = strData(0)
'            strOffEqNo2 = strData(1)
'            strOffEqNo3 = strData(2)
'      End Select
      If mCArrayOffEq(1, GCOL_2.C_2_RUNNING_NO) <> "" And mCArrayOffEq(1, GCOL_2.C_2_YEAR) <> "" Then
         strOffEqNo1 = mCArrayOffEq(1, GCOL_2.C_2_OFF_EQ_NO)
         strOffEqNo2 = mCArrayOffEq(1, GCOL_2.C_2_RUNNING_NO)
         strOffEqNo3 = mCArrayOffEq(1, GCOL_2.C_2_YEAR)
      End If
   End If

   frmDefine.P_OFF_EQ_NO_1 = strOffEqNo1
   frmDefine.P_OFF_EQ_NO_2 = strOffEqNo2
   frmDefine.P_OFF_EQ_NO_3 = strOffEqNo3

   If mDocStatus = DOC_STATUS_C And mUndefineQuantity > 0 Then
      frmDefine.Mode = Edit
   Else
      frmDefine.Mode = mMainMode
   End If

   Set frmDefine.P_CGRD_ARRAY = mOffEqCollection(mCArray(grdData.row, GCOL.C_KEY))
   Load frmDefine
   frmDefine.show vbModal
   
   If frmDefine.P_SELECTED Then
      Call mOffEqCollection.Remove(mCArray(grdData.row, GCOL.C_KEY))
      Call mOffEqCollection.Add(frmDefine.P_CGRD_ARRAY, mCArray(grdData.row, GCOL.C_KEY))
      Dim grdRow As Integer
      grdRow = grdData.row

      If mDocStatus = DOC_STATUS_C Then
         Call UpdateRegOfficeEquipDoc("2")
         
         If Not GetRegOfficeEquipDoc Then
            GoTo BEFORE_EXIT
         End If

         mMainMode = Ready
         mSubMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
      Else
         mCArray(grdData.row, GCOL.C_UNDEFINE_QUANTITY) = Format_Number(mCArray(grdData.row, GCOL.C_QUANTITY), 0) - Format_Number(frmDefine.P_CGRD_ARRAY.ItemCount, 0)
         mCGridEx.Rebind
      End If
   Else
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDefineOffEqNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim strData(GCOL.C_COUNT) As String
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   strData(GCOL.C_SEQUENCE) = mCArray.ItemCount + 1
   strData(GCOL.C_OFF_EQ_TYPE_NAME) = txtOffEqTypeName.Text
   strData(GCOL.C_ASSET_OFF_EQ_NAME) = txtAssetOffEqName.Text
   strData(GCOL.C_OFF_EQ_USEFUL_LIFE) = Format_Number(txtOffEqUsefulLife.Text, 0)
   strData(GCOL.C_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   strData(GCOL.C_UNDEFINE_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   strData(GCOL.C_PRICE) = Format_Number(txtPrice.Text)
   strData(GCOL.C_ASSET_OFF_EQ_ID) = mAssetOffEqID
   strData(GCOL.C_ASSET_OFF_EQ_CODE) = txtAssetOffEqCode.Text
   strData(GCOL.C_OFF_EQ_TYPE_CODE) = txtOffEqTypeCode.Text
   strData(GCOL.C_UNIT_NAME) = txtUnitShortName.Text
   strData(GCOL.C_OFF_EQ_PROPERTY) = txtProperty.Text
   strData(GCOL.C_OFF_EQ_MODEL) = txtModel.Text
   strData(GCOL.C_OFF_EQ_MAKE_CODE) = txtOffEqMakeCode.Text
   strData(GCOL.C_OFF_EQ_MAKE_ID) = txtOffEqMakeCode.tag
   strData(GCOL.C_OFF_EQ_MAKE_NAME) = txtOffEqMakeName.Text
   
   mKeyCount = mKeyCount + 1
   strData(GCOL.C_KEY) = mKeyCount
   mCArrayOffEq.Clear
   Call mOffEqCollection.Add(mCArrayOffEq, strData(GCOL.C_KEY))
   
   mCArray.Add (strData)
   mCGridEx.Rebind
   grdData.row = mCArray.ItemCount
   
   Call ClearSubData
   
   mLock.UnlockUI
   If txtAssetOffEqCode.Enabled And txtAssetOffEqCode.Visible Then
      txtAssetOffEqCode.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelItem_Click()
On Error GoTo ErrHandle
   
   Call ClearSubData
   mCGridEx.Rebind
   grdData.row = mCArray.ItemCount
   
   mSubMode = Ready
   Call SetLocalMode
   
   mLock.UnlockUI
   If cmdAddItem.Enabled And cmdAddItem.Visible Then
      cmdAddItem.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SearchClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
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

Private Sub cmdAssetOffEq_Click()
On Error GoTo ErrHandle
   
   Dim frmAssetOffEq As frmACCS425s
   
   Set frmAssetOffEq = New frmACCS425s
   Load frmAssetOffEq
   frmAssetOffEq.show vbModal
   
   If Not frmAssetOffEq.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtAssetOffEqCode.Text = frmAssetOffEq.P_ASSET_OFF_EQ_CODE
   txtAssetOffEqName.Text = frmAssetOffEq.P_ASSET_OFF_EQ_NAME
   mAssetOffEqID = frmAssetOffEq.P_ASSET_OFF_EQ_ID
   txtOffEqTypeCode.Text = frmAssetOffEq.P_OFF_EQ_TYPE_CODE
   txtOffEqTypeName.Text = frmAssetOffEq.P_OFF_EQ_TYPE_NAME
   txtOffEqUsefulLife.Text = frmAssetOffEq.P_ASSET_USEFUL_LIFE
   txtUnitShortName.Text = frmAssetOffEq.P_UNIT_SHORT_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAssetOffEq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   Call FillDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub optBudgetType_Click(Index As Integer)
   mBudgetType = Index + 1
End Sub

Private Sub optReceiptMethod_Click(Index As Integer)
   mReceiveMethod = Index + 1
End Sub

Private Sub txtAssetOffEqCode_Change()
On Error GoTo ErrHandle
   
   txtAssetOffEqName.Text = ""
   mAssetOffEqID = ""
   txtOffEqTypeCode.Text = ""
   txtOffEqTypeName.Text = ""
   txtUnitShortName.Text = ""
   txtOffEqUsefulLife.Text = ""
   If Len(txtDocNo.tag) > 0 Then GoTo BEFORE_EXIT
   txtQuantity.Text = ""
   txtPrice.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetOffEqCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetOffEqCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtAssetOffEqCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetOffEqCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetOffEqCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtAssetOffEqCode.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblAssetOffEq.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAssetOffEqCode.Enabled And txtAssetOffEqCode.Visible Then
         txtAssetOffEqCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchAssetOffEq Then
      mLock.UnlockUI
      If txtAssetOffEqCode.Enabled And txtAssetOffEqCode.Visible Then
         txtAssetOffEqCode.SetFocus
      End If
      GoTo BEFORE_EXIT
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

Private Sub txtAssetOffEqName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtAssetOffEqName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetOffEqName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   If mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData(True)
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtDocNo.Text, lblDocNo.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtDocNo.Enabled And txtDocNo.Visible Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetRegOfficeEquipDoc Then
      mLock.UnlockUI
      If txtDocNo.Enabled And txtDocNo.Visible Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqMakeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOffEqMakeName.Text = ""
   txtOffEqMakeCode.tag = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEqMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   If Not LoadOffEqMake Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEqMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtOffEqTypeCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqTypeName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtOffEqTypeName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEqTypeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqUsefulLife_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtOffEqUsefulLife)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEqUsefulLife_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPrice)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtQuantity)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRemark)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 7, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทครุภัณฑ์", 18, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 22, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน (ปี)", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 12, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 14, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยังไม่กำหนดหมายเลขฯ", 14, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REG_OFF_EQ_DOC_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ASSET_OFF_EQ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ASSET_OFF_EQ_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFF_EQ_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "KEY", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtAssetOffEqName.Enabled = False
   txtOffEqTypeCode.Enabled = False
   txtOffEqTypeName.Enabled = False
   
   txtDocNo.maxLength = 20
   txtRemark.maxLength = 250
   txtAssetOffEqCode.maxLength = 3
   txtSellerName.maxLength = 100
   txtSellerAddress.maxLength = 100
   txtSellerTelNo.maxLength = 20
   
   txtOffEqMakeCode.maxLength = 5
   txtOffEqMakeName.maxLength = 100
   
   txtOffEqUsefulLife.inputStyle = eNumberOnly
   txtQuantity.inputStyle = eNumberHasComma
   txtPrice.inputStyle = eCurrency
   
   txtOffEqUsefulLife.alignMent = vbCenter
   txtQuantity.alignMent = vbRightJustify
   txtPrice.alignMent = vbRightJustify
   
   txtOffEqUsefulLife.MaxValue = 99
   txtQuantity.MaxValue = 9999
   txtPrice.MaxValue = 9999999999999.99
   txtProperty.maxLength = 100
   txtModel.maxLength = 100
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   Dim i As Integer
   
   Index = 0
   txtDocNo.tabIndex = Index
   Index = Index + 1
   cmdDocNo.tabIndex = Index
   Index = Index + 1
   cmdF1281.tabIndex = Index
   Index = Index + 1
   mskDate(CA_DOC_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DOC_DATE).tabIndex = Index
   Index = Index + 1
   mskDate(CA_RECEIVE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_RECEIVE_DATE).tabIndex = Index
   Index = Index + 1
   cboDocType.tabIndex = Index
   Index = Index + 1
   txtSellerName.tabIndex = Index
   Index = Index + 1
   txtSellerAddress.tabIndex = Index
   Index = Index + 1
   txtSellerTelNo.tabIndex = Index
   Index = Index + 1
   For i = optBudgetType.LBound To optBudgetType.UBound
      optBudgetType(i).tabIndex = Index
      Index = Index + 1
   Next
   For i = optReceiptMethod.LBound To optReceiptMethod.UBound
      optReceiptMethod(i).tabIndex = Index
      Index = Index + 1
   Next
   txtRemark.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   txtAssetOffEqCode.tabIndex = Index
   Index = Index + 1
   cmdAssetOffEq.tabIndex = Index
   Index = Index + 1
   txtAssetOffEqName.tabIndex = Index
   Index = Index + 1
   txtOffEqTypeCode.tabIndex = Index
   Index = Index + 1
   txtOffEqTypeName.tabIndex = Index
   Index = Index + 1
   txtOffEqMakeCode.tabIndex = Index
   Index = Index + 1
   cmdOffEqMake.tabIndex = Index
   Index = Index + 1
   txtOffEqMakeName.tabIndex = Index
   Index = Index + 1
   txtProperty.tabIndex = Index
   Index = Index + 1
   txtModel.tabIndex = Index
   Index = Index + 1
   txtOffEqUsefulLife.tabIndex = Index
   Index = Index + 1
   txtQuantity.tabIndex = Index
   Index = Index + 1
   txtPrice.tabIndex = Index
   Index = Index + 1
   cmdAddItem.tabIndex = Index
   Index = Index + 1
   cmdEditItem.tabIndex = Index
   Index = Index + 1
   cmdDeleteItem.tabIndex = Index
   Index = Index + 1
   cmdDefineOffEqNo.tabIndex = Index
   Index = Index + 1
   cmdSaveItem.tabIndex = Index
   Index = Index + 1
   cmdCancelItem.tabIndex = Index
   Index = Index + 1
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdConfirm.tabIndex = Index
   Index = Index + 1
   cndDownload.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdConfirm.tag = "APPROVE"
   cndDownload.tag = "DOWNLOAD"
   Call InitForm_Style(Me)
   
   cboDocType.Clear
   cboDocType.AddItem A4_DOC_TYPE_01_DESC
   cboDocType.AddItem A4_DOC_TYPE_02_DESC
   cboDocType.AddItem A4_DOC_TYPE_03_DESC
   cboDocType.listindex = -1
   
   Set mCArrayOffEq = New CgrdArray
   Call mCArrayOffEq.init(GCOL_2.C_2_COUNT)
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData(Optional ByVal pClearOption As Boolean = False)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
            If pClearOption Then
               If obj.name <> txtDocNo.name Then
                  obj.Text = ""
                  obj.tag = ""
               End If
            Else
               obj.Text = ""
               obj.tag = ""
            End If
      ElseIf TypeOf obj Is MaskEdBox Then
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next
   optBudgetType(0).value = True
   optReceiptMethod(0).value = True
   mCArray.Clear
   mCGridEx.Rebind
   mKeyCount = 0
   mCArrayOffEq.Clear
   Set mOffEqCollection = New Collection

   mDocStatus = ""
   mTermsStatus = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle
   
   mRegOffEqDocDID = ""
   txtAssetOffEqCode.Text = ""
   txtAssetOffEqName.Text = ""
   mAssetOffEqID = ""
   txtOffEqTypeCode.Text = ""
   txtOffEqTypeName.Text = ""
   txtOffEqUsefulLife.Text = ""
   txtPrice.Text = ""
   txtProperty.Text = ""
   txtModel.Text = ""
   txtQuantity.Text = ""
   txtPrice.Text = ""
   txtUnitShortName.Text = ""
   txtOffEqMakeCode.Text = ""
   txtOffEqMakeCode.tag = ""
   txtOffEqMakeName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Sub SearchClick()
On Error GoTo ErrHandle
   
   Dim frmSearch As frmACCS401s
   
   Set frmSearch = New frmACCS401s
   Load frmSearch
   frmSearch.show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtDocNo.Text = frmSearch.P_DOC_NO
   txtDocNo.tag = ""
   
   If Not GetRegOfficeEquipDoc Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtAssetOffEqCode.Text = mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_CODE)
   txtAssetOffEqName.Text = mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_NAME)
   mAssetOffEqID = mCArray(grdData.row, GCOL.C_ASSET_OFF_EQ_ID)
   txtOffEqTypeCode.Text = mCArray(grdData.row, GCOL.C_OFF_EQ_TYPE_CODE)
   txtOffEqTypeName.Text = mCArray(grdData.row, GCOL.C_OFF_EQ_TYPE_NAME)
   txtOffEqUsefulLife.Text = mCArray(grdData.row, GCOL.C_OFF_EQ_USEFUL_LIFE)
   txtProperty.Text = mCArray(grdData.row, GCOL.C_OFF_EQ_PROPERTY)
   txtModel.Text = mCArray(grdData.row, GCOL.C_OFF_EQ_MODEL)
   txtQuantity.Text = mCArray(grdData.row, GCOL.C_QUANTITY)
   txtPrice.Text = mCArray(grdData.row, GCOL.C_PRICE)
   txtUnitShortName.Text = mCArray(grdData.row, GCOL.C_UNIT_NAME)
   txtOffEqMakeCode.Text = mCArray(grdData.row, GCOL.C_OFF_EQ_MAKE_CODE)
   txtOffEqMakeCode.tag = mCArray(grdData.row, GCOL.C_OFF_EQ_MAKE_ID)
   txtOffEqMakeName.Text = mCArray(grdData.row, GCOL.C_OFF_EQ_MAKE_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub CloneCgrdArray(mCArrayOld As CgrdArray, mCArrayNew As CgrdArray)
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim strData(GCOL_2.C_2_COUNT) As String
   
   Set mCArrayOld = New CgrdArray
   Call mCArrayOld.init(GCOL_2.C_2_COUNT)
   mCArrayOld.Clear
   For i = 1 To mCArrayNew.ItemCount
      strData(GCOL_2.C_2_SEQUENCE) = mCArrayNew(i, GCOL_2.C_2_SEQUENCE)
      strData(GCOL_2.C_2_OFF_EQ_TYPE_CODE) = mCArrayNew(i, GCOL_2.C_2_OFF_EQ_TYPE_CODE)
      strData(GCOL_2.C_2_OFF_EQ_NO) = mCArrayNew(i, GCOL_2.C_2_OFF_EQ_NO)
      strData(GCOL_2.C_2_RUNNING_NO) = mCArrayNew(i, GCOL_2.C_2_RUNNING_NO)
      strData(GCOL_2.C_2_YEAR) = mCArrayNew(i, GCOL_2.C_2_YEAR)
      strData(GCOL_2.C_2_OFF_EQ_ID) = mCArrayNew(i, GCOL_2.C_2_OFF_EQ_ID)

      mCArrayOld.Add strData
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloneCgrdArray")
   Err.Raise gErrhandler.LastErrNo, "CloneCgrdArray", gErrhandler.LastErrMsg
End Sub

Private Function EncodeDocType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_DOC_TYPE_01
         EncodeDocType = A4_DOC_TYPE_01
      Case CBO_DOC_TYPE_02
         EncodeDocType = A4_DOC_TYPE_02
      Case CBO_DOC_TYPE_03
         EncodeDocType = A4_DOC_TYPE_03
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeDocType")
   Err.Raise gErrhandler.LastErrNo, "EncodeDocType", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocType(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case A4_DOC_TYPE_01
         DecodeDocType = CBO_DOC_TYPE_01
      Case A4_DOC_TYPE_02
         DecodeDocType = CBO_DOC_TYPE_02
      Case A4_DOC_TYPE_03
         DecodeDocType = CBO_DOC_TYPE_03
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocType")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocType", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   Dim i As Integer
   
   ' MAIN MODE
   Select Case mMainMode
      ' INITIAL
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
                  obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Or obj.name = "cndDownload" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
    
         txtDocNo.Enabled = True
         cndDownload.Visible = True
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
         cmdF1281.Enabled = False
         lblStatus.Visible = False
         
      ' READY
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
                  obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Or obj.name = "cndDownload" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         cmdF1281.Enabled = False
         cndDownload.Visible = True
         
         Select Case mDocStatus
            Case DOC_STATUS_O
               cmdConfirm.Visible = True
               cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
               cmdCancelConfirm.Visible = False
               cmdCancelConfirm.Enabled = False
               lblStatus.Visible = False
               lblStatus.Caption = ""
            Case DOC_STATUS_C
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               cmdConfirm.Enabled = False
               cmdConfirm.Visible = False
               cmdCancelConfirm.Visible = True
               cmdCancelConfirm.Enabled = cBoolTag(cmdCancelConfirm.tag)
               lblStatus.Visible = True
         End Select
         
         
      ' ADD
      Case Add
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = False
         cmdF1281.Enabled = True
         mskDate(CA_DOC_DATE).Enabled = True
         cmdDate(CA_DOC_DATE).Enabled = True
         mskDate(CA_RECEIVE_DATE).Enabled = True
         cmdDate(CA_RECEIVE_DATE).Enabled = True
         cboDocType.Enabled = True
         txtRemark.Enabled = True
         txtSellerName.Enabled = True
         txtSellerAddress.Enabled = True
         txtSellerTelNo.Enabled = True
         For i = optBudgetType.LBound To optBudgetType.UBound
            optBudgetType(i).Enabled = True
         Next
         For i = optReceiptMethod.LBound To optReceiptMethod.UBound
            optReceiptMethod(i).Enabled = True
         Next
         
         cndDownload.Visible = False
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
         
      ' EDIT
      Case Edit
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = False
         cmdF1281.Enabled = False
         mskDate(CA_DOC_DATE).Enabled = True
         cmdDate(CA_DOC_DATE).Enabled = True
         mskDate(CA_RECEIVE_DATE).Enabled = True
         cmdDate(CA_RECEIVE_DATE).Enabled = True
         cboDocType.Enabled = True
         txtRemark.Enabled = True
         txtSellerName.Enabled = True
         txtSellerAddress.Enabled = True
         txtSellerTelNo.Enabled = True
         For i = optBudgetType.LBound To optBudgetType.UBound
            optBudgetType(i).Enabled = True
         Next
         For i = optReceiptMethod.LBound To optReceiptMethod.UBound
            optReceiptMethod(i).Enabled = True
         Next
         
         cndDownload.Visible = False
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
         
   End Select
   
   
   'SUB MODE
   Select Case mSubMode
      ' INITIAL
      Case Initial
         grdData.Enabled = True
         
         txtAssetOffEqCode.Enabled = False
         cmdAssetOffEq.Enabled = False
         txtOffEqUsefulLife.Enabled = False
         txtQuantity.Enabled = False
         txtPrice.Enabled = False
         txtProperty.Enabled = False
         txtModel.Enabled = False
         txtOffEqMakeCode.Enabled = False
         cmdOffEqMake.Enabled = False
         
         lblAssetOffEq.ForeColor = CONST_TEXT_BLACK
         lblOffEqUsefulLife.ForeColor = CONST_TEXT_BLACK
         lblQuantity.ForeColor = CONST_TEXT_BLACK
         lblPrice.ForeColor = CONST_TEXT_BLACK
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdDefineOffEqNo.Visible = False
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
         If mCArray.ItemCount <> 0 Then
            cmdDefineOffEqNo.Visible = True
            cmdDefineOffEqNo.Enabled = True
         Else
            cmdDefineOffEqNo.Visible = True
            cmdDefineOffEqNo.Enabled = False
         End If
         
      ' READY
      Case Ready
         grdData.Enabled = True
         
         If mCArray.ItemCount <> 0 Then
            txtAssetOffEqCode.Enabled = True
            cmdAssetOffEq.Enabled = True
            txtOffEqUsefulLife.Enabled = False
            txtQuantity.Enabled = True
            txtPrice.Enabled = True
            txtProperty.Enabled = True
            txtModel.Enabled = True
            txtOffEqMakeCode.Enabled = True
            cmdOffEqMake.Enabled = True
            
            lblAssetOffEq.ForeColor = CONST_TEXT_BLUE
            lblOffEqUsefulLife.ForeColor = CONST_TEXT_BLUE
            lblQuantity.ForeColor = CONST_TEXT_BLUE
            lblPrice.ForeColor = CONST_TEXT_BLUE
            
            cmdAddItem.Visible = True
            cmdAddItem.Enabled = True
            cmdEditItem.Visible = True
            cmdEditItem.Enabled = True
            cmdDeleteItem.Visible = True
            cmdDeleteItem.Enabled = True
            cmdDefineOffEqNo.Visible = True
            cmdDefineOffEqNo.Enabled = True
            cmdSaveItem.Visible = False
            cmdCancelItem.Visible = False
         Else
            txtAssetOffEqCode.Enabled = False
            cmdAssetOffEq.Enabled = False
            txtOffEqUsefulLife.Enabled = False
            txtQuantity.Enabled = False
            txtPrice.Enabled = False
            txtProperty.Enabled = False
            txtModel.Enabled = False
            txtOffEqMakeCode.Enabled = False
            cmdOffEqMake.Enabled = False
            
            lblAssetOffEq.ForeColor = CONST_TEXT_BLACK
            lblOffEqUsefulLife.ForeColor = CONST_TEXT_BLACK
            lblQuantity.ForeColor = CONST_TEXT_BLACK
            lblPrice.ForeColor = CONST_TEXT_BLACK
            
            cmdAddItem.Visible = True
            cmdAddItem.Enabled = True
            cmdEditItem.Visible = True
            cmdEditItem.Enabled = False
            cmdDeleteItem.Visible = True
            cmdDeleteItem.Enabled = False
            cmdDefineOffEqNo.Visible = True
            cmdDefineOffEqNo.Enabled = False
            cmdSaveItem.Visible = False
            cmdCancelItem.Visible = False
         End If
      
      ' ADD
      Case Add
         grdData.Enabled = False
         
         txtAssetOffEqCode.Enabled = True
         cmdAssetOffEq.Enabled = True
         txtOffEqUsefulLife.Enabled = False
         txtQuantity.Enabled = True
         txtPrice.Enabled = True
         txtProperty.Enabled = True
         txtModel.Enabled = True
         txtOffEqMakeCode.Enabled = True
         cmdOffEqMake.Enabled = True
         
         lblAssetOffEq.ForeColor = CONST_TEXT_BLUE
         lblOffEqUsefulLife.ForeColor = CONST_TEXT_BLUE
         lblQuantity.ForeColor = CONST_TEXT_BLUE
         lblPrice.ForeColor = CONST_TEXT_BLUE
         
         cmdAddItem.Visible = True
         cmdAddItem.Enabled = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdDefineOffEqNo.Visible = False
         cmdSaveItem.Visible = True
         cmdSaveItem.Enabled = True
         cmdCancelItem.Visible = True
         cmdCancelItem.Enabled = True
            
   End Select
   
   If Len(txtDocNo.tag) > 0 Then
      If mMainMode = Add Or mMainMode = Edit Then txtDocNo.Enabled = False
      cmdAddItem.Enabled = False
      cmdDeleteItem.Enabled = False
      mskDate(CA_DOC_DATE).Enabled = False
      cmdDate(CA_DOC_DATE).Enabled = False
      mskDate(CA_RECEIVE_DATE).Enabled = False
      cmdDate(CA_RECEIVE_DATE).Enabled = False
      txtQuantity.Enabled = False
      txtPrice.Enabled = False
      For i = optBudgetType.LBound To optBudgetType.UBound
         optBudgetType(i).Enabled = False
      Next
      For i = optReceiptMethod.LBound To optReceiptMethod.UBound
         optReceiptMethod(i).Enabled = False
      Next
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   ValidateMainData = False
   
   If Not AccValidate_Lengh(Trim$(txtDocNo.Text), lblDocNo.Caption, 1, 20, True) Then
      mLock.UnlockUI
      If txtDocNo.Enabled And txtDocNo.Visible Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_DOC_DATE).Text, lblDate(CA_DOC_DATE).Caption, True, True) Then
      mLock.UnlockUI
      If mskDate(CA_DOC_DATE).Enabled And mskDate(CA_DOC_DATE).Visible Then
         mskDate(CA_DOC_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_RECEIVE_DATE).Text, lblDate(CA_RECEIVE_DATE).Caption, True, False) Then
      mLock.UnlockUI
      If mskDate(CA_RECEIVE_DATE).Enabled And mskDate(CA_RECEIVE_DATE).Visible Then
         mskDate(CA_RECEIVE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate(CA_RECEIVE_DATE).Text, mskDate(CA_DOC_DATE).Text, lblDate(CA_RECEIVE_DATE).Caption, lblDate(CA_DOC_DATE).Caption, DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDate(CA_DOC_DATE).Enabled And mskDate(CA_DOC_DATE).Visible Then
         mskDate(CA_DOC_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboDocType.listindex < 0 Then
      MsgBox GetMsg(Require_Data_Combo, lblDocType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      If cboDocType.Enabled And cboDocType.Visible Then
         cboDocType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSellerName.Text, "ชื่อผู้ขาย/ผู้รับจ้าง/ผู้บริจาค", 0, txtSellerName.maxLength) Then
      mLock.UnlockUI
      If txtSellerName.Enabled And txtSellerName.Visible Then
         txtSellerName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Lengh(txtSellerAddress.Text, "ที่อยู่", 0, txtSellerAddress.maxLength) Then
      mLock.UnlockUI
      If txtSellerAddress.Enabled And txtSellerAddress.Visible Then
         txtSellerAddress.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSellerTelNo.Text, "โทร", 0, txtSellerTelNo.maxLength) Then
      mLock.UnlockUI
      If txtSellerTelNo.Enabled And txtSellerTelNo.Visible Then
         txtSellerTelNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount = 0 Then
      MsgBox GetMsg(Require_Data_InGrid, "รายการครุภัณฑ์สำนักงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdAddItem.Enabled And cmdAddItem.Visible Then
         cmdAddItem.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, GCOL.C_ASSET_OFF_EQ_ID) = "" Then
         MsgBox GetMsg(Require_Data_InGrid, "รหัสครุภัณฑ์สำนักงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdEditItem.Enabled And cmdEditItem.Visible Then
            cmdEditItem.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If mCArray(i, GCOL.C_OFF_EQ_USEFUL_LIFE) = "" Then
         MsgBox GetMsg(Require_Data_InGrid, "อายุการใช้งาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdEditItem.Enabled And cmdEditItem.Visible Then
            cmdEditItem.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Next i

   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   
   ValidateSubData = False
   
   If Len(Trim$(txtAssetOffEqCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, lblAssetOffEq.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAssetOffEqCode.Enabled And txtAssetOffEqCode.Visible Then
         txtAssetOffEqCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Len(mAssetOffEqID) = 0 Then
      If Not SearchAssetOffEq Then
         mLock.UnlockUI
         If txtAssetOffEqCode.Enabled And txtAssetOffEqCode.Visible Then
            txtAssetOffEqCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(txtProperty.Text, "ลักษณะ/คุณสมบัติ", 0, txtProperty.maxLength) Then
      mLock.UnlockUI
      If txtProperty.Enabled And txtProperty.Visible Then
         txtProperty.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtModel.Text, "รุ่นแบบ", 0, txtModel.maxLength) Then
      mLock.UnlockUI
      If txtModel.Enabled And txtModel.Visible Then
         txtModel.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtOffEqMakeCode.Text)) <> 0 Then
      If Len(Trim$(txtOffEqMakeCode.tag)) = 0 Then
         If Not LoadOffEqMake Then
            mLock.UnlockUI
            If txtOffEqMakeCode.Enabled And txtOffEqMakeCode.Visible Then
               txtOffEqMakeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   
   If Not AccValidate_Number(txtOffEqUsefulLife.Text, lblOffEqUsefulLife.Caption, True, False) Then
      mLock.UnlockUI
      If txtOffEqUsefulLife.Enabled And txtOffEqUsefulLife.Visible Then
         txtOffEqUsefulLife.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtQuantity.Text, lblQuantity.Caption, True, True) Then
      mLock.UnlockUI
      If txtQuantity.Enabled And txtQuantity.Visible Then
         txtQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtPrice.Text, lblPrice.Caption, True, False) Then
      mLock.UnlockUI
      If txtPrice.Enabled And txtPrice.Visible Then
         txtPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Select Case mSubMode
      Case Add
         For i = 1 To mCArray.ItemCount
            If mAssetOffEqID = mCArray(i, GCOL.C_ASSET_OFF_EQ_ID) And txtPrice.Text = mCArray(i, GCOL.C_PRICE) Then
               MsgBox GetMsg(Duplicate_Data, "ครุภัณฑ์ " & txtAssetOffEqName.Text & " ราคา " & txtPrice.Text & " บาท "), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If txtPrice.Enabled And txtPrice.Visible Then
                  txtPrice.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         Next i
      Case Ready
         For i = 1 To mCArray.ItemCount
            If i <> grdData.row Then
               If mAssetOffEqID = mCArray(i, GCOL.C_ASSET_OFF_EQ_ID) And txtPrice.Text = mCArray(i, GCOL.C_PRICE) Then
                  MsgBox GetMsg(Duplicate_Data, "ครุภัณฑ์ " & txtAssetOffEqName.Text & " ราคา " & txtPrice.Text & " บาท "), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtPrice.Enabled And txtPrice.Visible Then
                     txtPrice.SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
            End If
         Next i
   End Select
   
   ValidateSubData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   Err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
End Function

Private Function SearchAssetOffEq() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
    
   Dim strAssetOffEqCode As String
   Dim strUseFlag As String
   
   Dim rowCount As Integer
   Dim data(8) As String
   Dim tmp() As String
   Dim pData() As String
   Dim i, j As Long
   
   SearchAssetOffEq = False
   
   strServiceName = "A4_SrhAssetOffEq"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strAssetOffEqCode = Trim$(txtAssetOffEqCode.Text)
   strUseFlag = FLAG_Y
   
   If Not SASDAddVar(gSaSc, lngSin, "ASSET_OFF_EQ_CODE_FROM", strAssetOffEqCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "USE_FLAG", strUseFlag) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, lblAssetOffEq.Caption) Then
      GoTo BEFORE_EXIT
   End If
   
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
        
        txtOffEqTypeCode.Text = frmAssetOffEq.P_OFF_EQ_TYPE_CODE
        txtOffEqTypeName.Text = frmAssetOffEq.P_OFF_EQ_TYPE_NAME
        txtAssetOffEqCode.Text = frmAssetOffEq.P_ASSET_OFF_EQ_CODE
        txtAssetOffEqName.Text = frmAssetOffEq.P_ASSET_OFF_EQ_NAME
        txtOffEqUsefulLife.Text = frmAssetOffEq.P_ASSET_USEFUL_LIFE
        txtUnitShortName.Text = frmAssetOffEq.P_UNIT_SHORT_NAME
        mAssetOffEqID = frmAssetOffEq.P_ASSET_OFF_EQ_ID
   Else
        txtOffEqTypeCode.Text = GetDataSinglePipe(data(1))
        txtOffEqTypeName.Text = GetDataSinglePipe(data(2))
        txtAssetOffEqCode.Text = GetDataSinglePipe(data(3))
        txtAssetOffEqName.Text = GetDataSinglePipe(data(4))
        txtOffEqUsefulLife.Text = GetDataSinglePipe(data(5))
        txtUnitShortName.Text = GetDataSinglePipe(data(6))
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

Private Function GetRegOfficeEquipDoc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim lngRowOffEqNoCount As Long
   Dim lngColOffEqNoCount As Long
   Dim strData() As String
   Dim strData2() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   Dim strRecord() As String
   Dim strOffEqNoFull() As String
   Dim strOffEqTypeCode As String
   Dim strOffEqNo1 As String
   Dim strOffEqNo2 As String
   Dim strOffEqNo3 As String
   Dim btIndex As Integer
   Dim rmIndex As Integer
   
   Dim strF1281ID As String
   Dim StrRecPeriodNo As String
  
   Dim strOrgID As String
   Dim strDocNo As String
   
   GetRegOfficeEquipDoc = False
   
   strServiceName = "A4_GetRegOffEqDoc"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strDocNo = txtDocNo.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   txtDocNo.Text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   strF1281ID = SASDGetValue(gSaSc, lngSout, "F128_1_ID")
   If Len(strF1281ID) > 0 Then
      txtDocNo.tag = strF1281ID
      mskDate(CA_RECEIVE_DATE).tag = SASDGetValue(gSaSc, lngSout, "REC_PERIOD_NO")
   End If
   mTmpDocNo = txtDocNo.Text
   mRegOffEqDocID = SASDGetValue(gSaSc, lngSout, "REG_OFF_EQ_DOC_ID")
   mskDate(CA_DOC_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DOC_DATE"))
   strTmp = SASDGetValue(gSaSc, lngSout, "RECEIVE_DATE")
   mskDate(CA_RECEIVE_DATE).Text = IIf(Len(strTmp) = 0, gConstMskDate, ThaiDate(strTmp))
   cboDocType.listindex = DecodeDocType(SASDGetValue(gSaSc, lngSout, "DOC_TYPE"))
   txtRemark.Text = SASDGetValue(gSaSc, lngSout, "REMARK")
   mDocStatus = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   mTermsStatus = SASDGetValue(gSaSc, lngSout, "TERMS_STATUS")

   lblStatus.Caption = ""
   If mTermsStatus = "N" Then
      lblStatus.Caption = "ยังไม่กำหนดหมายเลขครุภัณฑ์"
   ElseIf mTermsStatus = "P" Then
      lblStatus.Caption = "กำหนดหมายเลขครุภัณฑ์แล้วบางส่วน"
   End If

   txtSellerName.Text = SASDGetValue(gSaSc, lngSout, "SELLER_NAME")
   txtSellerAddress.Text = SASDGetValue(gSaSc, lngSout, "SELLER_ADDRESS")
   txtSellerTelNo.Text = SASDGetValue(gSaSc, lngSout, "SELLER_TEL_NO")
   mBudgetType = SASDGetValue(gSaSc, lngSout, "BUDGET_TYPE")
   mReceiveMethod = SASDGetValue(gSaSc, lngSout, "RECEIVE_METHOD")

   btIndex = val(mBudgetType) - 1
   optBudgetType(btIndex).value = True
   
   rmIndex = val(mReceiveMethod) - 1
   optReceiptMethod(rmIndex).value = True
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_REG_OFF_EQ_DOC_D_ID, "REG_OFF_EQ_DOC_D_ID")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_USEFUL_LIFE, "OFF_EQ_USEFUL_LIFE")
      Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
      Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_PRICE, "PRICE")
      Call .SetValue(GCOL.C_UNDEFINE_QUANTITY, "UNDEFINE_QUANTITY")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")

      Set mOffEqCollection = New Collection
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = i
         strData(GCOL.C_KEY) = i
         strData(GCOL.C_REG_OFF_EQ_DOC_D_ID) = .GetValue(GCOL.C_REG_OFF_EQ_DOC_D_ID)
         strData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
         strData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
         strData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
         strData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
         strData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
         strData(GCOL.C_OFF_EQ_USEFUL_LIFE) = .GetValue(GCOL.C_OFF_EQ_USEFUL_LIFE)
         strData(GCOL.C_OFF_EQ_PROPERTY) = .GetValue(GCOL.C_OFF_EQ_PROPERTY)
         strData(GCOL.C_OFF_EQ_MODEL) = .GetValue(GCOL.C_OFF_EQ_MODEL)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         strData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
         strData(GCOL.C_UNDEFINE_QUANTITY) = Format_Number(.GetValue(GCOL.C_UNDEFINE_QUANTITY), 0)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
         strData(GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(GCOL.C_OFF_EQ_MAKE_ID)
         strData(GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(GCOL.C_OFF_EQ_MAKE_NAME)
         
         lngRowOffEqNoCount = val(SASDGetValue_Array(gSaSc, lngSout, "OFF_EQ_NO_CNT", i - 1))
         lngColOffEqNoCount = val(SASDGetValue_Array(gSaSc, lngSout, "COL_OFF_EQ_NO_CNT", i - 1))
         ReDim strData2(GCOL_2.C_2_COUNT) As String
         
         Set mCArrayOffEq = New CgrdArray
         Call mCArrayOffEq.init(GCOL_2.C_2_COUNT)
         mCArrayOffEq.Clear
         For j = 0 To lngRowOffEqNoCount - 1
            strRecord = Split(SASDGetValue_Array(gSaSc, lngSout, "RECORD[" & i - 1 & "]", j), "|")
            strData2(GCOL_2.C_2_SEQUENCE) = strRecord(0)
            strOffEqNoFull = Split(strRecord(1), "-")
            strData2(GCOL_2.C_2_OFF_EQ_ID) = strRecord(2)

            If UBound(strOffEqNoFull) <> -1 Then
               strOffEqTypeCode = strOffEqNoFull(0)
               Select Case UBound(strOffEqNoFull)
                  Case 1
                     strOffEqNo1 = strOffEqNoFull(1)
                  Case 2
                     strOffEqNo1 = strOffEqNoFull(1)
                     strOffEqNo2 = strOffEqNoFull(2)
                  Case 3
                     strOffEqNo1 = strOffEqNoFull(1)
                     strOffEqNo2 = strOffEqNoFull(2)
                     strOffEqNo3 = strOffEqNoFull(3)
               End Select
     
               strData2(GCOL_2.C_2_OFF_EQ_TYPE_CODE) = strOffEqTypeCode
               strData2(GCOL_2.C_2_OFF_EQ_NO) = strOffEqNo1
               strData2(GCOL_2.C_2_RUNNING_NO) = strOffEqNo2
               strData2(GCOL_2.C_2_YEAR) = strOffEqNo3

'               If Not mCArrayOffEq.Add(strData2) Then
'                  GoTo BEFORE_EXIT
'               End If
            End If

            If UBound(strOffEqNoFull) <> -1 Or mDocStatus = DOC_STATUS_C Then
               If Not mCArrayOffEq.Add(strData2) Then
                  GoTo BEFORE_EXIT
               End If
            End If
         Next j
         
         Call mOffEqCollection.Add(mCArrayOffEq, strData(GCOL.C_KEY))
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mKeyCount = mCArray.ItemCount
   mCGridEx.Rebind
   
   GetRegOfficeEquipDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetRegOfficeEquipDoc")
   Err.Raise gErrhandler.LastErrNo, "GetRegOfficeEquipDoc", gErrhandler.LastErrMsg
End Function

Private Function InsertRegOfficeEquipDoc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRecordCount As Long
   Dim lngOffEqNoRecordCount As Long
   
   Dim strOrgID As String
   Dim strDocNo As String
   Dim strF1281ID As String
   Dim strDocDate As String
   Dim strReceiveDate As String
   Dim StrRecPeriodNo As String
   Dim strDocType As String
   Dim strRemark As String
   Dim strSellerName As String
   Dim strSellerAddress As String
   Dim strSellerTelNo As String
   
   Dim strRecordCnt As String
   Dim strAssetOffEqID As String
   Dim strOffEqUsefulLife As String
   Dim strQuantity As String
   Dim strPrice As String
   Dim strOffEqProperty As String
   Dim strOffEqModel As String
   Dim strOffEqMakeID As String
   
   Dim strOffEqNoRecordCnt As String
   Dim strSeqNo As String
   Dim strOffEqNo As String
   
   InsertRegOfficeEquipDoc = False
   
   strServiceName = "A4_InsRegOffEqDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strDocNo = Trim$(txtDocNo.Text)
   strF1281ID = Trim$(txtDocNo.tag)
   strDocDate = DateDMY2YMD(mskDate(CA_DOC_DATE).Text)
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   StrRecPeriodNo = mskDate(CA_RECEIVE_DATE).tag
   strDocType = EncodeDocType(cboDocType.listindex)
   strRemark = Trim$(txtRemark.Text)
   strSellerName = txtSellerName.Text
   strSellerAddress = txtSellerAddress.Text
   strSellerTelNo = txtSellerTelNo.Text
   
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then
      GoTo BEFORE_EXIT
   End If
   If Len(strF1281ID) > 0 Then
      If Not SASDAddVar(gSaSc, lngSin, "F128_1_ID", strF1281ID) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSaSc, lngSin, "REC_PERIOD_NO", StrRecPeriodNo) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", strDocDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_TYPE", strDocType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_NAME", strSellerName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_ADDRESS", strSellerAddress) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_TEL_NO", strSellerTelNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", mBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_METHOD", mReceiveMethod) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecordCount = 0
   For i = 1 To mCArray.ItemCount
      strAssetOffEqID = mCArray(i, GCOL.C_ASSET_OFF_EQ_ID)
      strOffEqUsefulLife = UnFormat_Number(mCArray(i, GCOL.C_OFF_EQ_USEFUL_LIFE), 0)
      strQuantity = UnFormat_Number(mCArray(i, GCOL.C_QUANTITY), 0)
      strPrice = UnFormat_Number(mCArray(i, GCOL.C_PRICE))
      strOffEqProperty = mCArray(i, GCOL.C_OFF_EQ_PROPERTY)
      strOffEqModel = mCArray(i, GCOL.C_OFF_EQ_MODEL)
      strOffEqMakeID = mCArray(i, GCOL.C_OFF_EQ_MAKE_ID)
      
      lngRecordCount = lngRecordCount + 1
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "ASSET_OFF_EQ_ID", strAssetOffEqID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_USEFUL_LIFE", strOffEqUsefulLife, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_PROPERTY", strOffEqProperty, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_MODEL", strOffEqModel, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_MAKE_ID", strOffEqMakeID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "PRICE", strPrice, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      
      lngOffEqNoRecordCount = 0
      Call CloneCgrdArray(mCArrayOffEq, mOffEqCollection(mCArray(i, GCOL.C_KEY)))
      For j = 1 To mCArrayOffEq.ItemCount
         strSeqNo = mCArrayOffEq(j, GCOL_2.C_2_SEQUENCE)
         strOffEqNo = mCArrayOffEq(j, GCOL_2.C_2_OFF_EQ_TYPE_CODE) & "-" & mCArrayOffEq(j, GCOL_2.C_2_OFF_EQ_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_RUNNING_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_YEAR)
         
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SEQ_NO", strSeqNo, i - 1, j - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "OFF_EQ_NO", strOffEqNo, i - 1, j - 1) Then
            GoTo BEFORE_EXIT
         End If
         
         lngOffEqNoRecordCount = lngOffEqNoRecordCount + 1
      Next j
      
      strOffEqNoRecordCnt = Trim$(CStr(lngOffEqNoRecordCount))
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_NO_RECORD_CNT", strOffEqNoRecordCnt, i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   strRecordCnt = Trim$(CStr(lngRecordCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "RECORD_CNT", strRecordCnt) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      If lngRetCode = RET_DUPLICATE_DATA Then
         If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_DOC_NO Then
            mLock.UnlockUI
            If txtDocNo.Enabled And txtDocNo.Visible Then
               txtDocNo.SetFocus
            End If
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   InsertRegOfficeEquipDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertRegOfficeEquipDoc")
   Err.Raise gErrhandler.LastErrNo, "InsertRegOfficeEquipDoc", gErrhandler.LastErrMsg
End Function

Private Function UpdateRegOfficeEquipDoc(pServiceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim lngRecordCount As Long
   Dim lngOffEqNoRecordCount As Long
   
   Dim strRegOffEqDocID As String
   Dim strOrgID As String
   Dim strDocNo As String
   Dim strF1281ID As String
   Dim strDocDate As String
   Dim strReceiveDate As String
   Dim StrRecPeriodNo As String
   Dim strDocType As String
   Dim strRemark As String
   Dim strSellerName As String
   Dim strSellerAddress As String
   Dim strSellerTelNo As String
   
   Dim strRecordCnt As String
   Dim strRegOffEqDocDID As String
   Dim strAssetOffEqID As String
   Dim strOffEqUsefulLife As String
   Dim strQuantity As String
   Dim strPrice As String
   Dim strOffEqProperty As String
   Dim strOffEqModel As String
   Dim strOffEqMakeID As String
   
   Dim strOffEqNoRecordCnt As String
   Dim strSeqNo As String
   Dim strOffEqNo As String
   Dim strOffEqId As String
   
   UpdateRegOfficeEquipDoc = False
   
   strServiceName = "A4_UpdRegOffEqDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strRegOffEqDocID = mRegOffEqDocID
   strOrgID = gUser.ORG_ID
   strDocNo = Trim$(txtDocNo.Text)
   strF1281ID = Trim$(txtDocNo.tag)
   strDocDate = DateDMY2YMD(mskDate(CA_DOC_DATE).Text)
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   StrRecPeriodNo = mskDate(CA_RECEIVE_DATE).tag
   strDocType = EncodeDocType(cboDocType.listindex)
   strRemark = Trim$(txtRemark.Text)
   strSellerName = txtSellerName.Text
   strSellerAddress = txtSellerAddress.Text
   strSellerTelNo = txtSellerTelNo.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "REG_OFF_EQ_DOC_ID", strRegOffEqDocID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then
      GoTo BEFORE_EXIT
   End If
   If Len(strF1281ID) <> 0 Then
      If Not SASDAddVar(gSaSc, lngSin, "F128_1_ID", strF1281ID) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSaSc, lngSin, "REC_PERIOD_NO", StrRecPeriodNo) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", strDocDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_TYPE", strDocType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_NAME", strSellerName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_ADDRESS", strSellerAddress) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_TEL_NO", strSellerTelNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", mBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_METHOD", mReceiveMethod) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", pServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   
   If pServiceOption = "1" Then
      lngRecordCount = 0
      For i = 1 To mCArray.ItemCount
         strRegOffEqDocDID = mCArray(i, GCOL.C_REG_OFF_EQ_DOC_D_ID)
         strAssetOffEqID = mCArray(i, GCOL.C_ASSET_OFF_EQ_ID)
         strOffEqUsefulLife = UnFormat_Number(mCArray(i, GCOL.C_OFF_EQ_USEFUL_LIFE), 0)
         strQuantity = UnFormat_Number(mCArray(i, GCOL.C_QUANTITY), 0)
         strPrice = UnFormat_Number(mCArray(i, GCOL.C_PRICE))
         strOffEqProperty = mCArray(i, GCOL.C_OFF_EQ_PROPERTY)
         strOffEqModel = mCArray(i, GCOL.C_OFF_EQ_MODEL)
         strOffEqMakeID = mCArray(i, GCOL.C_OFF_EQ_MAKE_ID)
         
         lngRecordCount = lngRecordCount + 1
         
         If Not SASDAddVar_Array(gSaSc, lngSin, "REG_OFF_EQ_DOC_D_ID", strRegOffEqDocDID, i - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSaSc, lngSin, "ASSET_OFF_EQ_ID", strAssetOffEqID, i - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_USEFUL_LIFE", strOffEqUsefulLife, i - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_PROPERTY", strOffEqProperty, i - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_MODEL", strOffEqModel, i - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_MAKE_ID", strOffEqMakeID, i - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSaSc, lngSin, "PRICE", strPrice, i - 1) Then
            GoTo BEFORE_EXIT
         End If
         
         lngOffEqNoRecordCount = 0
         Set mCArrayOffEq = mOffEqCollection(mCArray(i, GCOL.C_KEY))
         For j = 1 To mCArrayOffEq.ItemCount
            strSeqNo = mCArrayOffEq(j, GCOL_2.C_2_SEQUENCE)
            strOffEqNo = mCArrayOffEq(j, GCOL_2.C_2_OFF_EQ_TYPE_CODE) & "-" & mCArrayOffEq(j, GCOL_2.C_2_OFF_EQ_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_RUNNING_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_YEAR)
   
            If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SEQ_NO", strSeqNo, i - 1, j - 1) Then
               GoTo BEFORE_EXIT
            End If
            If Not SASDAddVar_Array_2D(gSaSc, lngSin, "OFF_EQ_NO", strOffEqNo, i - 1, j - 1) Then
               GoTo BEFORE_EXIT
            End If
   
            lngOffEqNoRecordCount = lngOffEqNoRecordCount + 1
         Next j
         
         strOffEqNoRecordCnt = Trim$(CStr(lngOffEqNoRecordCount))
         
         If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_NO_RECORD_CNT", strOffEqNoRecordCnt, i - 1) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   ElseIf pServiceOption = "2" Then
      lngRecordCount = 1
      strRegOffEqDocDID = mCArray(grdData.row, GCOL.C_REG_OFF_EQ_DOC_D_ID)

      If Not SASDAddVar_Array(gSaSc, lngSin, "REG_OFF_EQ_DOC_D_ID", strRegOffEqDocDID, 0) Then
         GoTo BEFORE_EXIT
      End If

      lngOffEqNoRecordCount = 0
      Set mCArrayOffEq = mOffEqCollection(mCArray(grdData.row, GCOL.C_KEY))
      For j = 1 To mCArrayOffEq.ItemCount
         strSeqNo = mCArrayOffEq(j, GCOL_2.C_2_SEQUENCE)
         strOffEqNo = mCArrayOffEq(j, GCOL_2.C_2_OFF_EQ_TYPE_CODE) & "-" & mCArrayOffEq(j, GCOL_2.C_2_OFF_EQ_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_RUNNING_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_YEAR)
         strOffEqId = mCArrayOffEq(j, GCOL_2.C_2_OFF_EQ_ID)
         
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SEQ_NO", strSeqNo, 0, j - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "OFF_EQ_NO", strOffEqNo, 0, j - 1) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "OFF_EQ_ID", strOffEqId, 0, j - 1) Then
            GoTo BEFORE_EXIT
         End If

         lngOffEqNoRecordCount = lngOffEqNoRecordCount + 1
      Next j

      strOffEqNoRecordCnt = Trim$(CStr(lngOffEqNoRecordCount))

      If Not SASDAddVar_Array(gSaSc, lngSin, "OFF_EQ_NO_RECORD_CNT", strOffEqNoRecordCnt, 0) Then
         GoTo BEFORE_EXIT
      End If
   End If

   strRecordCnt = Trim$(CStr(lngRecordCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "RECORD_CNT", strRecordCnt) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      If lngRetCode = RET_DUPLICATE_DATA Then
         If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_DOC_NO Then
            mLock.UnlockUI
            If txtDocNo.Enabled And txtDocNo.Visible Then
               txtDocNo.SetFocus
            End If
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   UpdateRegOfficeEquipDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRegOfficeEquipDoc")
   Err.Raise gErrhandler.LastErrNo, "UpdateRegOfficeEquipDoc", gErrhandler.LastErrMsg
End Function

Private Function DeleteRegOfficeEquipDoc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strRegOffEqDocID As String
   
   DeleteRegOfficeEquipDoc = False
   
   strServiceName = "A4_DelRegOffEqDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strRegOffEqDocID = mRegOffEqDocID
   
   If Not SASDAddVar(gSaSc, lngSin, "REG_OFF_EQ_DOC_ID", strRegOffEqDocID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteRegOfficeEquipDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteRegOfficeEquipDoc")
   Err.Raise gErrhandler.LastErrNo, "DeleteRegOfficeEquipDoc", gErrhandler.LastErrMsg
End Function

Private Function ConfirmRegAssetDoc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceOption As String
   Dim strRegAssetDocID As String
   Dim strOrgID As String
   
   ConfirmRegAssetDoc = False
   
   strServiceName = "A4_ConfRegAssetDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SVO_OFF_EQ
   strRegAssetDocID = mRegOffEqDocID
   strOrgID = gUser.ORG_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REG_ASSET_DOC_ID", strRegAssetDocID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   ConfirmRegAssetDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmRegAssetDoc")
   Err.Raise gErrhandler.LastErrNo, "ConfirmRegAssetDoc", gErrhandler.LastErrMsg
End Function

Private Function CancelConfirmRegAssetDoc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceOption As String
   Dim strRegAssetDocID As String
   Dim strOrgID As String
   
   CancelConfirmRegAssetDoc = False
   
   strServiceName = "A4_CancelRegAssetDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SERVICE_OPTION
   strRegAssetDocID = mRegOffEqDocID
   strOrgID = gUser.ORG_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REG_ASSET_DOC_ID", strRegAssetDocID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   CancelConfirmRegAssetDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelConfirmRegAssetDoc")
   Err.Raise gErrhandler.LastErrNo, "CancelConfirmRegAssetDoc", gErrhandler.LastErrMsg
End Function

Private Function LoadOffEqMake() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim cls As clsPipeData
   
   LoadOffEqMake = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_CODE", txtOffEqMakeCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", "O") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A4_LstOffEqMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   rowCount = val(sData)
   
   Set cls = New clsPipeData
   ReDim pData(MAKE_COL.COL_COUNT1) As String
   
   With cls
      If Not .init(gSaSc, ColumnPipe, rowCount, MAKE_COL.COL_COUNT1, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(MAKE_COL.COL_OFF_EQ_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(MAKE_COL.COL_OFF_EQ_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(MAKE_COL.COL_OFF_EQ_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(MAKE_COL.COL_USE_FLAG, "USE_FLAG")
      Call .SetValue(MAKE_COL.COL_REMARK, "REMARK")
      Call .SetValue(MAKE_COL.COL_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(MAKE_COL.COL_CREATE_USER, "CREATE_USER")
      Call .SetValue(MAKE_COL.COL_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(MAKE_COL.COL_UPDATE_USER, "UPDATE_USER")
      
      For i = 1 To rowCount
         pData(MAKE_COL.COL_SEQ) = Format_Number(i, 0)
         pData(MAKE_COL.COL_OFF_EQ_ID) = .GetValue(MAKE_COL.COL_OFF_EQ_ID)
         pData(MAKE_COL.COL_OFF_EQ_CODE) = .GetValue(MAKE_COL.COL_OFF_EQ_CODE)
         pData(MAKE_COL.COL_OFF_EQ_NAME) = .GetValue(MAKE_COL.COL_OFF_EQ_NAME)
         pData(MAKE_COL.COL_USE_FLAG) = .GetValue(MAKE_COL.COL_USE_FLAG)
         pData(MAKE_COL.COL_REMARK) = .GetValue(MAKE_COL.COL_REMARK)
         pData(MAKE_COL.COL_CREATE_DATETIME) = ThaiDate(.GetValue(MAKE_COL.COL_CREATE_DATETIME))
         pData(MAKE_COL.COL_CREATE_USER) = .GetValue(MAKE_COL.COL_CREATE_USER)
         pData(MAKE_COL.COL_UPDATE_DATETIME) = ThaiDate(.GetValue(MAKE_COL.COL_UPDATE_DATETIME))
         pData(MAKE_COL.COL_UPDATE_USER) = .GetValue(MAKE_COL.COL_UPDATE_USER)
         
         txtOffEqMakeCode.Text = pData(MAKE_COL.COL_OFF_EQ_CODE)
         txtOffEqMakeCode.tag = pData(MAKE_COL.COL_OFF_EQ_ID)
         txtOffEqMakeName.Text = pData(MAKE_COL.COL_OFF_EQ_NAME)
      Next i
      
   End With
   
   LoadOffEqMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadOffEqMake")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Function LstF1281() As Boolean
On Error GoTo ErrHandle
   
   LstF1281 = False
   
   Dim frmSrh As frmACCS401i
   Set frmSrh = New frmACCS401i
   
   Call Load(frmSrh)
   Call frmSrh.show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   
   txtDocNo.Text = frmSrh.GET_F1281_NO
   txtDocNo.tag = frmSrh.GET_F1281_ID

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
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim rowCount As Integer
Dim pData() As String
Dim cls As clsPipeData
Dim strTmp As String
Dim btIndex As Integer
Dim rmIndex As Integer

Dim i As Integer
Dim j As Integer

GetF1281 = False

Dim sF1281 As String
Dim sF1281ID As String


Dim sDocType As String

   mCArray.Clear
   mCGridEx.Rebind

   sServiceName = "A4_LstOffEqForReg"
   
   sF1281 = txtDocNo.Text
   sF1281ID = txtDocNo.tag


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "D") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   
   If Not sF1281 = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "F128_1_NO", sF1281) Then GoTo BEFORE_EXIT
   End If

   If Not sF1281ID = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "F128_1_ID", sF1281ID) Then GoTo BEFORE_EXIT
   End If



   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Set cls = New clsPipeData
   ReDim pData(DATA_F128_1.COL_COUNT) As String

   With cls

      Call .init(gSaSc, ColumnPipe, rowCount, DATA_F128_1.COL_COUNT, rcode)
      Call .SetValue(DATA_F128_1.COL_DOC_TYPE, "DOC_TYPE")
      Call .SetValue(DATA_F128_1.COL_F128_1_NO, "F128_1_NO")
      Call .SetValue(DATA_F128_1.COL_REC_PERIOD_NO, "REC_PERIOD_NO")
      Call .SetValue(DATA_F128_1.COL_RECEIVE_DATE, "RECEIVE_DATE")
      Call .SetValue(DATA_F128_1.COL_REF_DOC_NO, "REF_DOC_NO")
      Call .SetValue(DATA_F128_1.COL_REF_DOC_DATE, "REF_DOC_DATE")
      Call .SetValue(DATA_F128_1.COL_RECEIVE_METHOD, "RECEIVE_METHOD")
      Call .SetValue(DATA_F128_1.COL_F128_1_ID, "F128_1_ID")
      Call .SetValue(DATA_F128_1.COL_ORG_ID, "ORG_ID")
      Call .SetValue(DATA_F128_1.COL_F128_ID, "F128_ID")
      Call .SetValue(DATA_F128_1.COL_F109_ID, "F109_ID")
      Call .SetValue(DATA_F128_1.COL_ORG_CODE, "ORG_CODE")
      Call .SetValue(DATA_F128_1.COL_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(DATA_F128_1.COL_ORG_NAME, "ORG_NAME")
      Call .SetValue(DATA_F128_1.COL_SELLER_NAME, "SELLER_NAME")
      Call .SetValue(DATA_F128_1.COL_SELLER_ADDRESS, "SELLER_ADDRESS")
      Call .SetValue(DATA_F128_1.COL_SELLER_TEL_NO, "COL_SELLER_TEL_NO")
      Call .SetValue(DATA_F128_1.COL_BUDGET_TYPE, "BUDGET_TYPE")
      
      
      For i = 0 To rowCount - 1
      
            For j = 0 To DATA_F128_1.COL_COUNT - 1
               Select Case j
                  Case DATA_F128_1.COL_SEQ
                  
                     pData(j) = Format_Number(i + 1, 0)
                  Case DATA_F128_1.COL_RECEIVE_DATE _
                     , DATA_F128_1.COL_REF_DOC_DATE
                     
                     pData(j) = ThaiDate(.GetValue(j))
                  Case Else
                  
                     pData(j) = .GetValue(j)
               End Select
            Next j
            pData(DATA_F128_1.COL_ORG) = pData(DATA_F128_1.COL_ORG_CODE) & "-" _
                                       & pData(DATA_F128_1.COL_SUBCODE) & Space(1) _
                                       & pData(DATA_F128_1.COL_ORG_NAME)
            pData(DATA_F128_1.COL_SELLER) = pData(DATA_F128_1.COL_SELLER_NAME) & Space(1) _
                                          & pData(DATA_F128_1.COL_SELLER_ADDRESS) & Space(1) _
                                          & pData(DATA_F128_1.COL_SELLER_TEL_NO)
      Next i

   End With
   
      txtDocNo.Text = pData(DATA_F128_1.COL_F128_1_NO)
      txtDocNo.tag = pData(DATA_F128_1.COL_F128_1_ID)
      
      mTmpDocNo = txtDocNo.Text
      mRegOffEqDocID = ""
      
      
      strTmp = pData(DATA_F128_1.COL_REF_DOC_DATE)
      mskDate(CA_DOC_DATE).Text = IIf(Len(strTmp) = 0, gConstMskDate, strTmp)
      
      strTmp = pData(DATA_F128_1.COL_RECEIVE_DATE)
      mskDate(CA_RECEIVE_DATE).Text = IIf(Len(strTmp) = 0, gConstMskDate, strTmp)
      mskDate(CA_RECEIVE_DATE).tag = IIf(Len(strTmp) = 0, "", pData(DATA_F128_1.COL_REC_PERIOD_NO))
      cboDocType.listindex = DecodeDocType(pData(DATA_F128_1.COL_DOC_TYPE))
      txtRemark.Text = ""
      mDocStatus = ""
      txtSellerName.Text = pData(DATA_F128_1.COL_SELLER_NAME)
      txtSellerAddress.Text = pData(DATA_F128_1.COL_SELLER_ADDRESS)
      txtSellerTelNo.Text = pData(DATA_F128_1.COL_SELLER_TEL_NO)
      mBudgetType = pData(DATA_F128_1.COL_BUDGET_TYPE)
      mReceiveMethod = pData(DATA_F128_1.COL_RECEIVE_METHOD)
      
      btIndex = val(mBudgetType) - 1
      optBudgetType(btIndex).value = True
      
      rmIndex = val(mReceiveMethod) - 1
      optReceiptMethod(rmIndex).value = True
      
      txtCreateUser.Text = ""
      txtCreateDatetime.Text = ""
      txtUpdateUser.Text = ""
      txtUpdateDatetime.Text = ""
   
   Set cls = Nothing
   
   rowCount = SASDGetValue(gSaSc, rcode, "D_ROW_COUNT")
   Set cls = New clsPipeData
   ReDim pData(GCOL.C_COUNT) As String

   With cls

      Call .init(gSaSc, ColumnPipe, rowCount, GCOL.C_COUNT, rcode)
'      Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(GCOL.C_ORDER_DETAIL, "ORDER_DETAIL")
      Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
      Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
      Call .SetValue(GCOL.C_OFF_EQ_USEFUL_LIFE, "OFF_EQ_USEFUL_LIFE")
'      Call .SetValue(GCOL.C_PC_COUNTRY, "PC_COUNTRY")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
'      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_SHORT_NAME")
      
      
      Set mOffEqCollection = New Collection
      Set mCArrayOffEq = New CgrdArray
      Call mCArrayOffEq.init(GCOL_2.C_2_COUNT)
      mCArrayOffEq.Clear
      
      For i = 0 To rowCount - 1
      
         For j = 0 To GCOL.C_COUNT - 1
            Select Case j
               Case GCOL.C_KEY, C_SEQUENCE
                    pData(j) = i + 1
               Case GCOL.C_QUANTITY
                  pData(j) = Format_Number(.GetValue(j), 0)
 
               Case GCOL.C_PRICE
                  pData(j) = Format_Number(.GetValue(j))
               
               Case GCOL.C_UNDEFINE_QUANTITY
                  pData(C_UNDEFINE_QUANTITY) = pData(C_QUANTITY)
               Case Else
                  pData(j) = .GetValue(j)
            End Select
         Next j
         
         If pData(GCOL.C_ASSET_OFF_EQ_NAME) = "" Then
            pData(GCOL.C_ASSET_OFF_EQ_NAME) = pData(GCOL.C_ORDER_DETAIL)
         End If
            
         mCArrayOffEq.Clear
         Call mOffEqCollection.Add(mCArrayOffEq, pData(GCOL.C_KEY))

            
         mCArray.Add pData
      Next i

   End With
      
   mKeyCount = mCArray.ItemCount
   mCGridEx.Rebind
   
   GetF1281 = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AfterGetData() As Boolean
On Error GoTo ErrHandle
   
   AfterGetData = False
   
   If mCArray.ItemCount > 0 Then mSubMode = Ready

   Call SetLocalMode
   
   AfterGetData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AfterGetData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

