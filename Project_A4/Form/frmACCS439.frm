VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS439 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7455
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11925
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7455
   ScaleWidth      =   11925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cndDownload 
      Caption         =   "ตัวอย่างไฟล์"
      Height          =   375
      Left            =   6680
      TabIndex        =   84
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   5320
      TabIndex        =   81
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancelConfirm 
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Left            =   5320
      TabIndex        =   83
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10415
      TabIndex        =   82
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10415
      TabIndex        =   80
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   79
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1330
      TabIndex        =   78
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2660
      TabIndex        =   77
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9080
      TabIndex        =   76
      Top             =   6720
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3990
      TabIndex        =   75
      Top             =   6720
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H80000014&
      Height          =   6700
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   90
         TabIndex        =   66
         Top             =   6100
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   570
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   100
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
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   100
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
            TabIndex        =   69
            TabStop         =   0   'False
            Top             =   100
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
            TabIndex        =   70
            TabStop         =   0   'False
            Top             =   100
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   74
            Top             =   160
            Width           =   435
         End
         Begin VB.Label lblCreateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2700
            TabIndex        =   73
            Top             =   160
            Width           =   645
         End
         Begin VB.Label lblUpdateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8460
            TabIndex        =   72
            Top             =   160
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5580
            TabIndex        =   71
            Top             =   160
            Width           =   675
         End
      End
      Begin VB.Frame fraDetail 
         BackColor       =   &H00E8EFE0&
         Height          =   1780
         Left            =   90
         TabIndex        =   36
         Top             =   4280
         Width           =   11535
         Begin VB.CommandButton cmdSaveItem 
            Caption         =   "บันทึกรายการ"
            Height          =   315
            Left            =   9435
            TabIndex        =   53
            Top             =   570
            Width           =   1545
         End
         Begin VB.CommandButton cmdAddItem 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   9435
            TabIndex        =   52
            Top             =   210
            Width           =   1545
         End
         Begin VB.CommandButton cmdCancelItem 
            Caption         =   "ยกเลิกรายการ"
            Height          =   315
            Left            =   9435
            TabIndex        =   51
            Top             =   945
            Width           =   1545
         End
         Begin VB.CommandButton cmdEditItem 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9435
            TabIndex        =   50
            Top             =   585
            Width           =   1545
         End
         Begin VB.CommandButton cmdDefineOffEqNo 
            Caption         =   "กำหนดหมายเลขครุภัณฑ์"
            Height          =   315
            Left            =   9435
            TabIndex        =   42
            Top             =   1335
            Width           =   1905
         End
         Begin VB.CommandButton cmdDeleteItem 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   9435
            TabIndex        =   41
            Top             =   960
            Width           =   1545
         End
         Begin VB.CommandButton cmdAssetSurvey 
            Caption         =   "..."
            Height          =   315
            Left            =   2265
            Style           =   1  'Graphical
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdMake 
            Caption         =   "..."
            Height          =   315
            Left            =   6550
            Style           =   1  'Graphical
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   585
            Width           =   375
         End
         Begin EMS.SmartTextBox txtMakeName 
            Height          =   315
            Left            =   6950
            TabIndex        =   37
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
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   5880
            TabIndex        =   39
            Top             =   600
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
         Begin EMS.SmartTextBox txtSurveyTypeCode 
            Height          =   315
            Left            =   1575
            TabIndex        =   43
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
         Begin EMS.SmartTextBox txtSurveyTypeName 
            Height          =   315
            Left            =   2295
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   585
            Width           =   2880
            _ExtentX        =   5080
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
         Begin EMS.SmartTextBox txtUsefulLife 
            Height          =   315
            Left            =   1575
            TabIndex        =   45
            Top             =   1350
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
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
            TabIndex        =   46
            Top             =   1350
            Width           =   1800
            _ExtentX        =   3175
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
            TabIndex        =   47
            Top             =   1350
            Width           =   930
            _ExtentX        =   1640
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtAssetSurveyCode 
            Height          =   315
            Left            =   1575
            TabIndex        =   48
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
         Begin EMS.SmartTextBox txtAssetSurveyName 
            Height          =   315
            Left            =   2670
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   210
            Width           =   6430
            _ExtentX        =   11351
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
         Begin EMS.SmartTextBox txtUnitName 
            Height          =   315
            Left            =   7900
            TabIndex        =   54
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
            Left            =   1575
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
            TabIndex        =   56
            Top             =   960
            Width           =   3220
            _ExtentX        =   5689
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
         Begin VB.Label lblQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2430
            TabIndex        =   65
            Top             =   1410
            Width           =   495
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
            TabIndex        =   64
            Top             =   1410
            Width           =   960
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
            TabIndex        =   63
            Top             =   1410
            Width           =   1245
         End
         Begin VB.Label lblAssetOffEq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ครุภัณฑ์สำรวจ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   62
            Top             =   270
            Width           =   990
         End
         Begin VB.Label lblOffEqType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทครุภัณฑ์"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   105
            TabIndex        =   61
            Top             =   645
            Width           =   1395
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
            TabIndex        =   60
            Top             =   1410
            Width           =   645
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "ลักษณะ/คุณสมบัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   255
            TabIndex        =   59
            Top             =   1020
            Width           =   1245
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
         Begin VB.Label lblOffEqMake 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            Height          =   195
            Left            =   5520
            TabIndex        =   57
            Top             =   660
            Width           =   300
         End
      End
      Begin VB.Frame fraHeader 
         BackColor       =   &H00FFFFFF&
         Height          =   2880
         Left            =   90
         TabIndex        =   3
         Top             =   100
         Width           =   11535
         Begin VB.ComboBox cboDocType 
            Height          =   315
            ItemData        =   "frmACCS439.frx":0000
            Left            =   2250
            List            =   "frmACCS439.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   570
            Width           =   5235
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   7080
            Style           =   1  'Graphical
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   195
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   9855
            Style           =   1  'Graphical
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   195
            Width           =   375
         End
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   315
            Left            =   4290
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   195
            Width           =   375
         End
         Begin VB.Frame Frame1 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame1"
            Height          =   405
            Left            =   690
            TabIndex        =   12
            Top             =   1620
            Width           =   8385
            Begin VB.OptionButton optBudgetType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เงินงบประมาณ"
               Height          =   285
               Index           =   0
               Left            =   1530
               TabIndex        =   16
               Top             =   60
               Width           =   1485
            End
            Begin VB.OptionButton optBudgetType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เงินนอกงบประมาณ"
               Height          =   285
               Index           =   1
               Left            =   3090
               TabIndex        =   15
               Top             =   60
               Width           =   1725
            End
            Begin VB.OptionButton optBudgetType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เงินบริจาค/เงินช่วยเหลือ"
               Height          =   285
               Index           =   2
               Left            =   4920
               TabIndex        =   14
               Top             =   60
               Width           =   2115
            End
            Begin VB.OptionButton optBudgetType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "อื่นๆ"
               Height          =   285
               Index           =   3
               Left            =   7230
               TabIndex        =   13
               Top             =   60
               Width           =   705
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "ประเภทเงิน"
               Height          =   195
               Left            =   580
               TabIndex        =   17
               Top             =   60
               Width           =   825
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame2"
            Height          =   375
            Left            =   690
            TabIndex        =   4
            Top             =   2040
            Width           =   9555
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ตกลงราคา"
               Height          =   255
               Index           =   0
               Left            =   1530
               TabIndex        =   10
               Top             =   60
               Width           =   1185
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "สอบราคา"
               Height          =   255
               Index           =   1
               Left            =   2880
               TabIndex        =   9
               Top             =   60
               Width           =   1185
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ประกวดราคา"
               Height          =   255
               Index           =   2
               Left            =   4140
               TabIndex        =   8
               Top             =   60
               Width           =   1455
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "วิธีพิเศษ"
               Height          =   255
               Index           =   3
               Left            =   5670
               TabIndex        =   7
               Top             =   60
               Width           =   1185
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "รับบริจาค"
               Height          =   255
               Index           =   4
               Left            =   6990
               TabIndex        =   6
               Top             =   60
               Width           =   1185
            End
            Begin VB.OptionButton optReceiptMethod 
               BackColor       =   &H00FFFFFF&
               Caption         =   "อื่นๆ"
               Height          =   255
               Index           =   5
               Left            =   8340
               TabIndex        =   5
               Top             =   60
               Width           =   825
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "วิธีการได้มา"
               Height          =   195
               Left            =   580
               TabIndex        =   11
               Top             =   60
               Width           =   825
            End
         End
         Begin EMS.SmartTextBox txtSellerName 
            Height          =   315
            Left            =   2250
            TabIndex        =   18
            Top             =   920
            Width           =   3700
            _ExtentX        =   6535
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   2250
            TabIndex        =   23
            Top             =   195
            Width           =   2010
            _ExtentX        =   3545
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
            Left            =   5955
            TabIndex        =   24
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
            Left            =   8730
            TabIndex        =   25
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
            TabIndex        =   26
            Top             =   2440
            Width           =   8960
            _ExtentX        =   15796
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
            Left            =   2250
            TabIndex        =   27
            Top             =   1280
            Width           =   8960
            _ExtentX        =   15796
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
            Left            =   7710
            TabIndex        =   28
            Top             =   920
            Width           =   3500
            _ExtentX        =   6165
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
            Left            =   8855
            TabIndex        =   85
            Top             =   570
            Width           =   2355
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
            TabIndex        =   1
            Top             =   630
            Width           =   1080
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
            TabIndex        =   35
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
            Left            =   5040
            TabIndex        =   34
            Top             =   255
            Width           =   840
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ตรวจรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   7770
            TabIndex        =   33
            Top             =   255
            Width           =   885
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1455
            TabIndex        =   32
            Top             =   2500
            Width           =   675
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
            TabIndex        =   31
            Top             =   980
            Width           =   1830
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1830
            TabIndex        =   30
            Top             =   1340
            Width           =   300
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "โทร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7320
            TabIndex        =   29
            Top             =   975
            Width           =   270
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1200
         Left            =   90
         TabIndex        =   2
         Top             =   3020
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   2117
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
         FormatStyle(1)  =   "frmACCS439.frx":0004
         FormatStyle(2)  =   "frmACCS439.frx":0160
         FormatStyle(3)  =   "frmACCS439.frx":0210
         FormatStyle(4)  =   "frmACCS439.frx":02C4
         FormatStyle(5)  =   "frmACCS439.frx":039C
         FormatStyle(6)  =   "frmACCS439.frx":0454
         FormatStyle(7)  =   "frmACCS439.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmACCS439.frx":0554
      End
   End
End
Attribute VB_Name = "frmACCS439"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS439"
Private Const SCREEN_ID = "ACCS439"
Private Const TITLE_NAME = "ลงทะเบียนคุมสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"

Private Enum GCOL
   C_SEQUENCE
   C_SURVEY_TYPE_NAME
   C_ASSET_SURVEY_NAME
   C_USEFUL_LIFE
   C_QUANTITY
   C_UNIT_NAME
   C_PRICE
   C_UNDEFINE_QUANTITY
   C_REG_SURVEY_DOC_D_ID
   C_ASSET_SURVEY_ID
   C_UNIT_ID
   C_ASSET_SURVEY_CODE
   C_SURVEY_TYPE_CODE
   C_PROPERTY_DESC
   C_MODEL
   C_MAKE_CODE
   C_MAKE_ID
   C_MAKE_NAME
   C_ORDER_DETAIL
   C_KEY
   C_COUNT
End Enum

Private Enum GCOL_2
   C_2_SEQUENCE
   C_2_SURVEY_TYPE_CODE
   C_2_SURVEY_NO
   C_2_RUNNING_NO
   C_2_YEAR
   C_2_SURVEY_ID
   C_2_COUNT
End Enum


Private Enum MAKE_COL
   COL_SEQ
   COL_MAKE_CODE
   COL_MAKE_NAME
   COL_USE_FLAG
   COL_REMARK
   
   'hide
   
   COL_MAKE_ID
   COL_CREATE_USER
   COL_CREATE_DATETIME
   COL_UPDATE_USER
   COL_UPDATE_DATETIME
   COL_COUNT1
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

Private mRegSurveyDocID As String
Private mRegSurveyDocDID As String
Private mAssetSurveyID As String
Private mDocStatus As String
Private mTermsStatus As String
Private mTmpDocNo As String
Private mKeyCount As Integer
Private mBudgetType As String
Private mReceiveMethod As String
Private mRecPeriodNo As String

Private Sub cmdCancelConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ยืนยันการยกเลิกลงทะเบียนคุมสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   '
   'Call service to cancel confirm
   '
   If Not CancelConfirmRegAssetDoc Then
      GoTo BEFORE_EXIT
   End If
   
   If Not A4_GetRegSurveyDoc Then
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

Private Sub cmdMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmACCS436
Set frm = New frmACCS436
   frm.DataGroup = "S"
   frm.show vbModal
   
   
   If frm.Choose Then
      txtMakeCode.Text = frm.OffMakeCode
      txtMakeCode.tag = frm.OffMakeID
      txtMakeName.Text = frm.OffMakeName
   End If
   
   
   Call Unload(frm)
   Set frm = Nothing
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_Click")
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
      If Not mSmtis.RecvFile(frmGhost.SmarTISc1, fPath, fName, gTemplateFileIdSurvey) Then GoTo BEFORE_EXIT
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ลงทะเบียนคุมสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteRegSurveyDoc Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   
   mMainMode = Initial
   mMainMode = Initial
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
   
   If MsgBox(GetMsg(Confirmation, "ยืนยันข้อมูลลงทะเบียนคุมสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ConfirmRegAssetDoc Then
      GoTo BEFORE_EXIT
   End If
   
   If Not A4_GetRegSurveyDoc Then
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
         If Not A4_InsRegSurveyDoc Then
            GoTo BEFORE_EXIT
         End If
         
      Case Edit
         If Not A4_UpdRegSurveyDoc("1") Then
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   If Not A4_GetRegSurveyDoc Then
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
         
         If Not A4_GetRegSurveyDoc Then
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
   If txtAssetSurveyCode.Enabled And txtAssetSurveyCode.Visible Then
      txtAssetSurveyCode.SetFocus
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
   Or txtSurveyTypeCode.Text <> mCArray(grdData.row, GCOL.C_SURVEY_TYPE_CODE) _
   Or txtAssetSurveyCode.Text <> mCArray(grdData.row, GCOL.C_ASSET_SURVEY_CODE) Then
      Set mCArrayOffEq = New CgrdArray
      Call mCArrayOffEq.init(GCOL_2.C_2_COUNT)
      mCArrayOffEq.Clear
      Call mOffEqCollection.Remove(mCArray(grdData.row, GCOL.C_KEY))
      Call mOffEqCollection.Add(mCArrayOffEq, mCArray(grdData.row, GCOL.C_KEY))

      mCArray(grdData.row, GCOL.C_UNDEFINE_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   End If
   mCArray(grdData.row, GCOL.C_SURVEY_TYPE_NAME) = txtSurveyTypeName.Text
   mCArray(grdData.row, GCOL.C_ASSET_SURVEY_NAME) = txtAssetSurveyName.Text
   mCArray(grdData.row, GCOL.C_USEFUL_LIFE) = Format_Number(txtUsefulLife.Text, 0)
   mCArray(grdData.row, GCOL.C_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   mCArray(grdData.row, GCOL.C_PRICE) = Format_Number(txtPrice.Text)
   mCArray(grdData.row, GCOL.C_ASSET_SURVEY_ID) = mAssetSurveyID
   mCArray(grdData.row, GCOL.C_ASSET_SURVEY_CODE) = txtAssetSurveyCode.Text
   mCArray(grdData.row, GCOL.C_SURVEY_TYPE_CODE) = txtSurveyTypeCode.Text
   mCArray(grdData.row, GCOL.C_PROPERTY_DESC) = txtProperty.Text
   mCArray(grdData.row, GCOL.C_MODEL) = txtModel.Text
   mCArray(grdData.row, GCOL.C_MAKE_CODE) = txtMakeCode.Text
   mCArray(grdData.row, GCOL.C_MAKE_ID) = txtMakeCode.tag
   mCArray(grdData.row, GCOL.C_MAKE_NAME) = txtMakeName.Text
   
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการสินทรัพย์ กลุ่มครุภัณฑ์สำรวจ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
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
   
   Dim frmDefine As frmACCS439_1
   Dim strData() As String
   Dim strSurveyNo1 As String
   Dim strSurveyNo2 As String
   Dim strSurveyNo3 As String
   Dim mUndefineQuantity As Integer

   Set frmDefine = New frmACCS439_1
   frmDefine.P_SURVEY_TYPE_CODE = mCArray(grdData.row, GCOL.C_SURVEY_TYPE_CODE)
   frmDefine.P_SURVEY_TYPE_NAME = mCArray(grdData.row, GCOL.C_SURVEY_TYPE_NAME)
   strSurveyNo1 = mCArray(grdData.row, GCOL.C_ASSET_SURVEY_CODE)
   strSurveyNo3 = right$(mskDate(1).Text, 2)
   frmDefine.P_QUANTITY = mCArray(grdData.row, GCOL.C_QUANTITY)
   mUndefineQuantity = mCArray(grdData.row, GCOL.C_UNDEFINE_QUANTITY)

'   Set mCArrayOffEq = mOffEqCollection(mCArray(grdData.row, GCOL.C_KEY))
   Call CloneCgrdArray(mCArrayOffEq, mOffEqCollection(mCArray(grdData.row, GCOL.C_KEY)))
   If mCArrayOffEq.ItemCount <> 0 Then
'      strData = Split(mCArrayOffEq(1, GCOL_2.C_2_SURVEY_NO), "-")
'      Select Case UBound(strData)
'         Case 0
'            strSurveyNo2 = strData(0)
'         Case 1
'            If Len(strData(0)) = 4 Then
'               strSurveyNo2 = strData(0)
'               strSurveyNo3 = strData(1)
'            Else
'               strSurveyNo1 = strData(0)
'               strSurveyNo2 = strData(1)
'            End If
'         Case 2
'            strSurveyNo1 = strData(0)
'            strSurveyNo2 = strData(1)
'            strSurveyNo3 = strData(2)
'      End Select

      If mCArrayOffEq(1, GCOL_2.C_2_RUNNING_NO) <> "" And mCArrayOffEq(1, GCOL_2.C_2_YEAR) <> "" Then
         strSurveyNo1 = mCArrayOffEq(1, GCOL_2.C_2_SURVEY_NO)
         strSurveyNo2 = mCArrayOffEq(1, GCOL_2.C_2_RUNNING_NO)
         strSurveyNo3 = mCArrayOffEq(1, GCOL_2.C_2_YEAR)
      End If
   End If

   frmDefine.P_SURVEY_NO_1 = strSurveyNo1
   frmDefine.P_SURVEY_NO_2 = strSurveyNo2
   frmDefine.P_SURVEY_NO_3 = strSurveyNo3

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
         Call A4_UpdRegSurveyDoc("2")
   
         If Not A4_GetRegSurveyDoc Then GoTo BEFORE_EXIT
   
         mMainMode = Ready
         mSubMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode

         If grdData.Enabled And grdData.Visible Then
               grdData.SetFocus
               grdData.row = grdRow
         End If
      Else
         mCArray(grdData.row, GCOL.C_UNDEFINE_QUANTITY) = Format_Number(mCArray(grdData.row, GCOL.C_QUANTITY), 0) - Format_Number(frmDefine.P_CGRD_ARRAY.ItemCount, 0)
         mCGridEx.Rebind
      End If
   Else
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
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
   strData(GCOL.C_SURVEY_TYPE_NAME) = txtSurveyTypeName.Text
   strData(GCOL.C_ASSET_SURVEY_NAME) = txtAssetSurveyName.Text
   strData(GCOL.C_USEFUL_LIFE) = Format_Number(txtUsefulLife.Text, 0)
   strData(GCOL.C_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   strData(GCOL.C_UNDEFINE_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   strData(GCOL.C_PRICE) = Format_Number(txtPrice.Text)
   strData(GCOL.C_ASSET_SURVEY_ID) = mAssetSurveyID
   strData(GCOL.C_ASSET_SURVEY_CODE) = txtAssetSurveyCode.Text
   strData(GCOL.C_SURVEY_TYPE_CODE) = txtSurveyTypeCode.Text
   strData(GCOL.C_UNIT_NAME) = txtUnitName.Text
   strData(GCOL.C_PROPERTY_DESC) = txtProperty.Text
   strData(GCOL.C_MODEL) = txtModel.Text
   strData(GCOL.C_MAKE_CODE) = txtMakeCode.Text
   strData(GCOL.C_MAKE_ID) = txtMakeCode.tag
   strData(GCOL.C_MAKE_NAME) = txtMakeName.Text
   
   mKeyCount = mKeyCount + 1
   strData(GCOL.C_KEY) = mKeyCount
   mCArrayOffEq.Clear
   Call mOffEqCollection.Add(mCArrayOffEq, strData(GCOL.C_KEY))
   
   mCArray.Add (strData)
   mCGridEx.Rebind
   grdData.row = mCArray.ItemCount
   
   Call ClearSubData
   
   mLock.UnlockUI
   If txtAssetSurveyCode.Enabled And txtAssetSurveyCode.Visible Then
      txtAssetSurveyCode.SetFocus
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

Private Sub cmdAssetSurvey_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS422s
   
   Set frm = New frmACCS422s
   Load frm
   frm.show vbModal
   
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtAssetSurveyCode.Text = frm.P_ASSET_SURVEY_CODE
   txtAssetSurveyName.Text = frm.P_ASSET_SURVEY_NAME
   mAssetSurveyID = frm.P_ASSET_SURVEY_ID
   txtSurveyTypeCode.Text = frm.P_SURVEY_TYPE_CODE
   txtSurveyTypeName.Text = frm.P_SURVEY_TYPE_NAME
   txtUsefulLife.Text = frm.P_USEFUL_LIFE
   txtUnitName.Text = frm.P_UNIT_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAssetSurvey_Click")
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

Private Sub txtAssetSurveyCode_Change()
On Error GoTo ErrHandle
   
   txtAssetSurveyName.Text = ""
   mAssetSurveyID = ""
   txtSurveyTypeCode.Text = ""
   txtSurveyTypeName.Text = ""
   txtUnitName.Text = ""
   txtUsefulLife.Text = ""
   If Len(txtDocNo.tag) > 0 Then GoTo BEFORE_EXIT
   txtQuantity.Text = ""
   txtPrice.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetSurveyCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtAssetSurveyCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetSurveyCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtAssetSurveyCode.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblAssetOffEq.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAssetSurveyCode.Enabled And txtAssetSurveyCode.Visible Then
         txtAssetSurveyCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchAssetSurvey Then
      mLock.UnlockUI
      If txtAssetSurveyCode.Enabled And txtAssetSurveyCode.Visible Then
         txtAssetSurveyCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetSurveyName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtAssetSurveyName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetSurveyName_GotFocus")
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
   
   If Not A4_GetRegSurveyDoc Then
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

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtMakeName.Text = ""
   txtMakeCode.tag = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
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
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyTypeCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtSurveyTypeCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyTypeName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtSurveyTypeName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyTypeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtUsefulLife_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtUsefulLife)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUsefulLife_GotFocus")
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
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REG_SURVEY_DOC_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ASSET_SURVEY_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ASSET_SURVEY_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SURVEY_TYPE_CODE", 0, jgexAlignCenter, , , False)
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
   
   txtAssetSurveyName.Enabled = False
   txtSurveyTypeCode.Enabled = False
   txtSurveyTypeName.Enabled = False
   
   txtDocNo.maxLength = 20
   txtRemark.maxLength = 250
   txtAssetSurveyCode.maxLength = 3
   txtSellerName.maxLength = 100
   txtSellerAddress.maxLength = 250
   txtSellerTelNo.maxLength = 50
   
   txtMakeCode.maxLength = 5
   txtMakeName.maxLength = 100
   
   txtUsefulLife.inputStyle = eNumberOnly
   txtQuantity.inputStyle = eNumberHasComma
   txtPrice.inputStyle = eCurrency
   
   txtUsefulLife.alignMent = vbCenter
   txtQuantity.alignMent = vbCenter
   txtPrice.alignMent = vbRightJustify
   
   txtUsefulLife.MaxValue = 99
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
   txtSellerTelNo.tabIndex = Index
   Index = Index + 1
   txtSellerAddress.tabIndex = Index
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
   txtAssetSurveyCode.tabIndex = Index
   Index = Index + 1
   cmdAssetSurvey.tabIndex = Index
   Index = Index + 1
   txtAssetSurveyName.tabIndex = Index
   Index = Index + 1
   txtSurveyTypeCode.tabIndex = Index
   Index = Index + 1
   txtSurveyTypeName.tabIndex = Index
   Index = Index + 1
   txtMakeCode.tabIndex = Index
   Index = Index + 1
   cmdMake.tabIndex = Index
   Index = Index + 1
   txtMakeName.tabIndex = Index
   Index = Index + 1
   txtProperty.tabIndex = Index
   Index = Index + 1
   txtModel.tabIndex = Index
   Index = Index + 1
   txtUsefulLife.tabIndex = Index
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
   cmdCancelConfirm.tag = "CANCEL"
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
   
   mRegSurveyDocDID = ""
   txtAssetSurveyCode.Text = ""
   txtAssetSurveyName.Text = ""
   mAssetSurveyID = ""
   txtSurveyTypeCode.Text = ""
   txtSurveyTypeName.Text = ""
   txtUsefulLife.Text = ""
   txtPrice.Text = ""
   txtProperty.Text = ""
   txtModel.Text = ""
   txtQuantity.Text = ""
   txtPrice.Text = ""
   txtUnitName.Text = ""
   txtMakeCode.Text = ""
   txtMakeCode.tag = ""
   txtMakeName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Sub SearchClick()
On Error GoTo ErrHandle
   
   Dim frmSearch As frmACCS439s
   
   Set frmSearch = New frmACCS439s
   Load frmSearch
   frmSearch.show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtDocNo.Text = frmSearch.P_REG_DOC_NO
   txtDocNo.tag = ""
   
   If Not A4_GetRegSurveyDoc Then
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
   
   txtAssetSurveyCode.Text = mCArray(grdData.row, GCOL.C_ASSET_SURVEY_CODE)
   txtAssetSurveyName.Text = mCArray(grdData.row, GCOL.C_ASSET_SURVEY_NAME)
   mAssetSurveyID = mCArray(grdData.row, GCOL.C_ASSET_SURVEY_ID)
   txtSurveyTypeCode.Text = mCArray(grdData.row, GCOL.C_SURVEY_TYPE_CODE)
   txtSurveyTypeName.Text = mCArray(grdData.row, GCOL.C_SURVEY_TYPE_NAME)
   txtUsefulLife.Text = mCArray(grdData.row, GCOL.C_USEFUL_LIFE)
   txtProperty.Text = mCArray(grdData.row, GCOL.C_PROPERTY_DESC)
   txtModel.Text = mCArray(grdData.row, GCOL.C_MODEL)
   txtQuantity.Text = mCArray(grdData.row, GCOL.C_QUANTITY)
   txtPrice.Text = mCArray(grdData.row, GCOL.C_PRICE)
   txtUnitName.Text = mCArray(grdData.row, GCOL.C_UNIT_NAME)
   txtMakeCode.Text = mCArray(grdData.row, GCOL.C_MAKE_CODE)
   txtMakeCode.tag = mCArray(grdData.row, GCOL.C_MAKE_ID)
   txtMakeName.Text = mCArray(grdData.row, GCOL.C_MAKE_NAME)
   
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
      strData(GCOL_2.C_2_SURVEY_TYPE_CODE) = mCArrayNew(i, GCOL_2.C_2_SURVEY_TYPE_CODE)
      strData(GCOL_2.C_2_SURVEY_NO) = mCArrayNew(i, GCOL_2.C_2_SURVEY_NO)
      strData(GCOL_2.C_2_RUNNING_NO) = mCArrayNew(i, GCOL_2.C_2_RUNNING_NO)
      strData(GCOL_2.C_2_YEAR) = mCArrayNew(i, GCOL_2.C_2_YEAR)
      strData(GCOL_2.C_2_SURVEY_ID) = mCArrayNew(i, GCOL_2.C_2_SURVEY_ID)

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
         cndDownload.Visible = True
         
         Select Case mDocStatus
            Case DOC_STATUS_O
               cmdConfirm.Visible = True
               cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
               cmdCancelConfirm.Visible = False
               cmdCancelConfirm.Enabled = False
               lblStatus.Visible = False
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
         lblStatus.Visible = False
         
      ' EDIT
      Case Edit
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = False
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
         lblStatus.Visible = False
         
   End Select
   
   
   'SUB MODE
   Select Case mSubMode
      ' INITIAL
      Case Initial
         grdData.Enabled = True
         
         txtAssetSurveyCode.Enabled = False
         cmdAssetSurvey.Enabled = False
         txtUsefulLife.Enabled = False
         txtQuantity.Enabled = False
         txtPrice.Enabled = False
         txtMakeCode.Enabled = False
         cmdMake.Enabled = False
         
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
            txtAssetSurveyCode.Enabled = True
            cmdAssetSurvey.Enabled = True
            txtUsefulLife.Enabled = False
            txtQuantity.Enabled = True
            txtPrice.Enabled = True
            txtProperty.Enabled = True
            txtModel.Enabled = True
            txtMakeCode.Enabled = True
            cmdMake.Enabled = True
            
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
            txtAssetSurveyCode.Enabled = False
            cmdAssetSurvey.Enabled = False
            txtUsefulLife.Enabled = False
            txtQuantity.Enabled = False
            txtPrice.Enabled = False
            txtMakeCode.Enabled = False
            cmdMake.Enabled = False
            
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
         
         txtAssetSurveyCode.Enabled = True
         cmdAssetSurvey.Enabled = True
         txtUsefulLife.Enabled = False
         txtQuantity.Enabled = True
         txtPrice.Enabled = True
         txtProperty.Enabled = True
         txtModel.Enabled = True
         txtMakeCode.Enabled = True
         cmdMake.Enabled = True
         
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
      MsgBox GetMsg(Require_Data_InGrid, "รายการครุภัณฑ์สำรวจ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdAddItem.Enabled And cmdAddItem.Visible Then
         cmdAddItem.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, GCOL.C_ASSET_SURVEY_ID) = "" Then
         MsgBox GetMsg(Require_Data_InGrid, "รหัสครุภัณฑ์สำรวจ"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdEditItem.Enabled And cmdEditItem.Visible Then
            cmdEditItem.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If mCArray(i, GCOL.C_USEFUL_LIFE) = "" Then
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
   
   If Len(Trim$(txtAssetSurveyCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, lblAssetOffEq.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAssetSurveyCode.Enabled And txtAssetSurveyCode.Visible Then
         txtAssetSurveyCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Len(mAssetSurveyID) = 0 Then
      If Not SearchAssetSurvey Then
         mLock.UnlockUI
         If txtAssetSurveyCode.Enabled And txtAssetSurveyCode.Visible Then
            txtAssetSurveyCode.SetFocus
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
   
   If Len(Trim$(txtMakeCode.Text)) <> 0 Then
      If Len(Trim$(txtMakeCode.tag)) = 0 Then
         If Not LoadOffEqMake Then
            mLock.UnlockUI
            If txtMakeCode.Enabled And txtMakeCode.Visible Then
               txtMakeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   
   If Not AccValidate_Number(txtUsefulLife.Text, lblOffEqUsefulLife.Caption, True, False) Then
      mLock.UnlockUI
      If txtUsefulLife.Enabled And txtUsefulLife.Visible Then
         txtUsefulLife.SetFocus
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
            If mAssetSurveyID = mCArray(i, GCOL.C_ASSET_SURVEY_ID) And txtPrice.Text = mCArray(i, GCOL.C_PRICE) Then
               MsgBox GetMsg(Duplicate_Data, "ครุภัณฑ์ " & txtAssetSurveyName.Text & " ราคา " & txtPrice.Text & " บาท "), vbExclamation, MSG_TITLE_EXCLAMATION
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
               If mAssetSurveyID = mCArray(i, GCOL.C_ASSET_SURVEY_ID) And txtPrice.Text = mCArray(i, GCOL.C_PRICE) Then
                  MsgBox GetMsg(Duplicate_Data, "ครุภัณฑ์ " & txtAssetSurveyName.Text & " ราคา " & txtPrice.Text & " บาท "), vbExclamation, MSG_TITLE_EXCLAMATION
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

Private Function SearchAssetSurvey() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
    
   Dim strAssetSurveyCode As String
   Dim strUseFlag As String
   
   Dim rowCount As Integer
   Dim data(8) As String
   Dim tmp() As String
   Dim pData() As String
   Dim i, j As Long
   
   SearchAssetSurvey = False
   
   strServiceName = "A4_LstAssetSurvey"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strAssetSurveyCode = Trim$(txtAssetSurveyCode.Text)
   strUseFlag = FLAG_Y
   
   If Not SASDAddVar(gSaSc, lngSin, "SURVEY_CODE_FR", strAssetSurveyCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USE_FLAG", strUseFlag) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, lblAssetOffEq.Caption) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   data(1) = SASDGetValue(gSaSc, lngSout, "SURVEY_TYPE_CODE")
   data(2) = SASDGetValue(gSaSc, lngSout, "SURVEY_TYPE_NAME")
   data(3) = SASDGetValue(gSaSc, lngSout, "ASSET_SURVEY_CODE")
   data(4) = SASDGetValue(gSaSc, lngSout, "ASSET_SURVEY_NAME")
   data(5) = SASDGetValue(gSaSc, lngSout, "USEFUL_LIFE")
   data(6) = SASDGetValue(gSaSc, lngSout, "UNIT_NAME")
   data(7) = SASDGetValue(gSaSc, lngSout, "USE_FLAG")
   data(8) = SASDGetValue(gSaSc, lngSout, "ASSET_SURVEY_ID")
   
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
        
        Dim frmAssetSurvey As frmACCS422s
        
        Set frmAssetSurvey = New frmACCS422s
        Load frmAssetSurvey
        frmAssetSurvey.P_DATA(rowCount) = pData
        frmAssetSurvey.show vbModal
        
        If Not frmAssetSurvey.P_SELECTED Then
           GoTo BEFORE_EXIT
        End If
        
        txtSurveyTypeCode.Text = frmAssetSurvey.P_SURVEY_TYPE_CODE
        txtSurveyTypeName.Text = frmAssetSurvey.P_SURVEY_TYPE_NAME
        txtAssetSurveyCode.Text = frmAssetSurvey.P_ASSET_SURVEY_CODE
        txtAssetSurveyName.Text = frmAssetSurvey.P_ASSET_SURVEY_NAME
        txtUsefulLife.Text = frmAssetSurvey.P_USEFUL_LIFE
        txtUnitName.Text = frmAssetSurvey.P_UNIT_NAME
         mAssetSurveyID = frmAssetSurvey.P_ASSET_SURVEY_ID
   Else
        txtSurveyTypeCode.Text = GetDataSinglePipe(data(1))
        txtSurveyTypeName.Text = GetDataSinglePipe(data(2))
        txtAssetSurveyCode.Text = GetDataSinglePipe(data(3))
        txtAssetSurveyName.Text = GetDataSinglePipe(data(4))
        txtUsefulLife.Text = GetDataSinglePipe(data(5))
        txtUnitName.Text = GetDataSinglePipe(data(6))
        mAssetSurveyID = GetDataSinglePipe(data(8))
   End If
   
   SearchAssetSurvey = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchAssetSurvey")
   Err.Raise gErrhandler.LastErrNo, "SearchAssetSurvey", gErrhandler.LastErrMsg
End Function

Private Function A4_GetRegSurveyDoc() As Boolean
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
   Dim lngRowSurveyNoCount As Long
   Dim lngColSurveyNoCount As Long
   Dim strData() As String
   Dim strData2() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   Dim strRecord() As String
   Dim strSurveyNoFull() As String
   Dim strSurveyTypeCode As String
   Dim strSurveyNo1 As String
   Dim strSurveyNo2 As String
   Dim strSurveyNo3 As String
   Dim strSurveyID As String
   Dim btIndex As Integer
   Dim rmIndex As Integer
   Dim mUndefineQuantity As Integer
   
   Dim StrRecPeriodNo As String
   Dim Index As Integer
   
   A4_GetRegSurveyDoc = False
   
   strServiceName = "A4_GetRegSurveyDoc"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
     
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mRegSurveyDocID = SASDGetValue(gSaSc, lngSout, "REG_SURVEY_DOC_ID")
   txtDocNo.Text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   mTmpDocNo = txtDocNo.Text
   mskDate(CA_DOC_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DOC_DATE"))
   strTmp = SASDGetValue(gSaSc, lngSout, "RECEIVE_DATE")
   mskDate(CA_RECEIVE_DATE).Text = IIf(Len(strTmp) = 0, gConstMskDate, ThaiDate(strTmp))
   cboDocType.listindex = DecodeDocType(SASDGetValue(gSaSc, lngSout, "DOC_TYPE"))
   txtSellerName.Text = SASDGetValue(gSaSc, lngSout, "SELLER_NAME")
   txtSellerAddress.Text = SASDGetValue(gSaSc, lngSout, "SELLER_ADDRESS")
   txtSellerTelNo.Text = SASDGetValue(gSaSc, lngSout, "SELLER_TEL_NO")
   mBudgetType = SASDGetValue(gSaSc, lngSout, "BUDGET_TYPE")
   btIndex = val(mBudgetType) - 1
   optBudgetType(btIndex).value = True
   
   mReceiveMethod = SASDGetValue(gSaSc, lngSout, "RECEIVE_METHOD")
   rmIndex = val(mReceiveMethod) - 1
   optReceiptMethod(rmIndex).value = True
   
   mRecPeriodNo = SASDGetValue(gSaSc, lngSout, "REC_PERIOD_NO")
   txtRemark.Text = SASDGetValue(gSaSc, lngSout, "REMARK")
   mDocStatus = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   mTermsStatus = SASDGetValue(gSaSc, lngSout, "TERMS_STATUS")
   lblStatus.Caption = GetTermsStatusName(mTermsStatus)
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_DTL_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_DTL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
   
      Call .SetValue(GCOL.C_REG_SURVEY_DOC_D_ID, "REG_SURVEY_DOC_D_ID")
      Call .SetValue(GCOL.C_ASSET_SURVEY_ID, "ASSET_SURVEY_ID")
      Call .SetValue(GCOL.C_ASSET_SURVEY_CODE, "ASSET_SURVEY_CODE")
      Call .SetValue(GCOL.C_ASSET_SURVEY_NAME, "ASSET_SURVEY_NAME")
      Call .SetValue(GCOL.C_SURVEY_TYPE_CODE, "SURVEY_TYPE_CODE")
      Call .SetValue(GCOL.C_SURVEY_TYPE_NAME, "SURVEY_TYPE_NAME")
      Call .SetValue(GCOL.C_USEFUL_LIFE, "USEFUL_LIFE")
      Call .SetValue(GCOL.C_PROPERTY_DESC, "PROPERTY_DESC")
      Call .SetValue(GCOL.C_MODEL, "MODEL_DESC")
      Call .SetValue(GCOL.C_MAKE_ID, "MAKE_ID")
      Call .SetValue(GCOL.C_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(GCOL.C_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_PRICE, "PRICE")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNDEFINE_QUANTITY, "UNDEFINE_QUANTITY")

      Set mOffEqCollection = New Collection
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = i
         strData(GCOL.C_KEY) = i
         strData(GCOL.C_REG_SURVEY_DOC_D_ID) = .GetValue(GCOL.C_REG_SURVEY_DOC_D_ID)
         strData(GCOL.C_ASSET_SURVEY_ID) = .GetValue(GCOL.C_ASSET_SURVEY_ID)
         strData(GCOL.C_ASSET_SURVEY_CODE) = .GetValue(GCOL.C_ASSET_SURVEY_CODE)
         strData(GCOL.C_ASSET_SURVEY_NAME) = .GetValue(GCOL.C_ASSET_SURVEY_NAME)
         strData(GCOL.C_SURVEY_TYPE_CODE) = .GetValue(GCOL.C_SURVEY_TYPE_CODE)
         strData(GCOL.C_SURVEY_TYPE_NAME) = .GetValue(GCOL.C_SURVEY_TYPE_NAME)
         strData(GCOL.C_USEFUL_LIFE) = .GetValue(GCOL.C_USEFUL_LIFE)
         strData(GCOL.C_PROPERTY_DESC) = .GetValue(GCOL.C_PROPERTY_DESC)
         strData(GCOL.C_MODEL) = .GetValue(GCOL.C_MODEL)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         strData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_MAKE_CODE) = .GetValue(GCOL.C_MAKE_CODE)
         strData(GCOL.C_MAKE_ID) = .GetValue(GCOL.C_MAKE_ID)
         strData(GCOL.C_MAKE_NAME) = .GetValue(GCOL.C_MAKE_NAME)
         strData(GCOL.C_UNDEFINE_QUANTITY) = Format_Number(.GetValue(GCOL.C_UNDEFINE_QUANTITY), 0)
         
         lngRowSurveyNoCount = val(SASDGetValue_Array(gSaSc, lngSout, "ROW_SURVEY_NO_CNT", i - 1))
         lngColSurveyNoCount = val(SASDGetValue_Array(gSaSc, lngSout, "COL_SURVEY_NO_CNT", i - 1))
         ReDim strData2(GCOL_2.C_2_COUNT) As String
         
         Set mCArrayOffEq = New CgrdArray
         Call mCArrayOffEq.init(GCOL_2.C_2_COUNT)
         mCArrayOffEq.Clear
         For j = 0 To lngRowSurveyNoCount - 1
            strRecord = Split(SASDGetValue_Array(gSaSc, lngSout, "SURVEY_NO[" & i - 1 & "]", j), "|")
            strData2(GCOL_2.C_2_SEQUENCE) = strRecord(0)
            strSurveyNoFull = Split(strRecord(1), "-")
            strData2(GCOL_2.C_2_SURVEY_ID) = strRecord(2)
            
            If UBound(strSurveyNoFull) <> -1 Then
               strSurveyTypeCode = strSurveyNoFull(0)
               Select Case UBound(strSurveyNoFull)
                  Case 1
                     strSurveyNo1 = strSurveyNoFull(1)
                  Case 2
                     strSurveyNo1 = strSurveyNoFull(1)
                     strSurveyNo2 = strSurveyNoFull(2)
                  Case 3
                     strSurveyNo1 = strSurveyNoFull(1)
                     strSurveyNo2 = strSurveyNoFull(2)
                     strSurveyNo3 = strSurveyNoFull(3)
               End Select
               
               strData2(GCOL_2.C_2_SURVEY_TYPE_CODE) = strSurveyTypeCode
               strData2(GCOL_2.C_2_SURVEY_NO) = strSurveyNo1
               strData2(GCOL_2.C_2_RUNNING_NO) = strSurveyNo2
               strData2(GCOL_2.C_2_YEAR) = strSurveyNo3

'               If Not mCArrayOffEq.Add(strData2) Then
'                  GoTo BEFORE_EXIT
'               End If
            End If

            If UBound(strSurveyNoFull) <> -1 Or mDocStatus = DOC_STATUS_C Then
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
   
   A4_GetRegSurveyDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_GetRegSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "A4_GetRegSurveyDoc", gErrhandler.LastErrMsg
End Function

Private Function GetData(strRecord() As String, ByRef Index As Integer) As String
On Error GoTo ErrHandle
   Dim strData As String
   strData = strRecord(Index)
   Index = Index + 1
   GetData = strData
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function A4_InsRegSurveyDoc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRecordCount As Long
   Dim lngSurveyNoRecordCnt As Long
   
   Dim strOrgID As String
   Dim strDocNo As String
   Dim strDocDate As String
   Dim strReceiveDate As String
   Dim strDocType As String
   Dim strSellerName As String
   Dim strSellerTelNo As String
   Dim strSellerAddress As String
   Dim strBudgetType As String
   Dim strReceiveMethod As String
   Dim StrRecPeriodNo As String
   Dim strRemark As String
   
   Dim strRecordCnt As String
   Dim strAssetSurveyID As String
   Dim strUsefulLife As String
   Dim strProperty As String
   Dim strModel As String
   Dim strMakeID As String
   Dim strQuantity As String
   Dim strPrice As String

   Dim strSurveyNoRecordCnt As String
   Dim strSeqNo As String
   Dim strSurveyNo As String
   
   A4_InsRegSurveyDoc = False
   
   strServiceName = "A4_InsRegSurveyDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   strOrgID = gUser.ORG_ID
   strDocNo = txtDocNo.Text
   strDocDate = DateDMY2YMD(mskDate(CA_DOC_DATE).Text)
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   StrRecPeriodNo = mskDate(CA_RECEIVE_DATE).tag
   strDocType = EncodeDocType(cboDocType.listindex)
   strRemark = IIf(Trim$(txtRemark.Text) = "", "", txtRemark.Text)
   strSellerName = IIf(Trim$(txtSellerName.Text) = "", "", txtSellerName.Text)
   strSellerAddress = IIf(Trim$(txtSellerAddress.Text) = "", "", txtSellerAddress.Text)
   strSellerTelNo = IIf(Trim$(txtSellerTelNo.Text) = "", "", txtSellerTelNo.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", strDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_TYPE", strDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_NAME", strSellerName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_ADDRESS", strSellerAddress) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_TEL_NO", strSellerTelNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", mBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_METHOD", mReceiveMethod) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_PERIOD_NO", StrRecPeriodNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then GoTo BEFORE_EXIT

   lngRecordCount = 0
   For i = 1 To mCArray.ItemCount
      strAssetSurveyID = mCArray(i, GCOL.C_ASSET_SURVEY_ID)
      strUsefulLife = UnFormat_Number(mCArray(i, GCOL.C_USEFUL_LIFE), 0)
      strQuantity = UnFormat_Number(mCArray(i, GCOL.C_QUANTITY), 0)
      strPrice = UnFormat_Number(mCArray(i, GCOL.C_PRICE))
      strProperty = mCArray(i, GCOL.C_PROPERTY_DESC)
      strModel = mCArray(i, GCOL.C_MODEL)
      strMakeID = mCArray(i, GCOL.C_MAKE_ID)
      
      lngRecordCount = lngRecordCount + 1
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "ASSET_SURVEY_ID", strAssetSurveyID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "USEFUL_LIFE", strUsefulLife, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "PROPERTY_DESC", strProperty, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "MODEL_DESC", strModel, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "MAKE_ID", strMakeID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "PRICE", strPrice, i - 1) Then GoTo BEFORE_EXIT
      
      lngSurveyNoRecordCnt = 0
      Call CloneCgrdArray(mCArrayOffEq, mOffEqCollection(mCArray(i, GCOL.C_KEY)))
      For j = 1 To mCArrayOffEq.ItemCount
         strSeqNo = mCArrayOffEq(j, GCOL_2.C_2_SEQUENCE)
         strSurveyNo = mCArrayOffEq(j, GCOL_2.C_2_SURVEY_TYPE_CODE) & "-" & mCArrayOffEq(j, GCOL_2.C_2_SURVEY_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_RUNNING_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_YEAR)
         
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SEQ_NO", strSeqNo, i - 1, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SURVEY_NO", strSurveyNo, i - 1, j - 1) Then GoTo BEFORE_EXIT
         
         lngSurveyNoRecordCnt = lngSurveyNoRecordCnt + 1
      Next j
      
      strSurveyNoRecordCnt = Trim$(CStr(lngSurveyNoRecordCnt))
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "SURVEY_NO_RECORD_CNT", strSurveyNoRecordCnt, i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   strRecordCnt = Trim$(CStr(lngRecordCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", strRecordCnt) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT
      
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
   
   A4_InsRegSurveyDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_InsRegSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "A4_InsRegSurveyDoc", gErrhandler.LastErrMsg
End Function

Private Function A4_UpdRegSurveyDoc(pServiceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim lngRecordCount As Long
   Dim lngSurveyNoRecordCnt As Long
   
   Dim strRegSurveyDocID As String
   Dim strOrgID As String
   Dim strDocNo As String
   Dim strDocDate As String
   Dim strReceiveDate As String
   Dim StrRecPeriodNo As String
   Dim strDocType As String
   Dim strRemark As String
   Dim strSellerName As String
   Dim strSellerAddress As String
   Dim strSellerTelNo As String
   
   Dim strRecordCnt As String
   Dim strRegSurveyDocDID As String
   Dim strAssetSurveyID As String
   Dim strUsefulLife As String
   Dim strQuantity As String
   Dim strPrice As String
   Dim strProperty As String
   Dim strModel As String
   Dim strMakeID As String
   
   Dim strSurveyNoRecordCnt As String
   Dim strSeqNo As String
   Dim strSurveyNo As String
   Dim strSurveyID As String
   
   A4_UpdRegSurveyDoc = False
   
   strServiceName = "A4_UpdRegSurveyDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strRegSurveyDocID = mRegSurveyDocID
   strOrgID = gUser.ORG_ID
   strDocNo = txtDocNo.Text
   strDocDate = DateDMY2YMD(mskDate(CA_DOC_DATE).Text)
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   StrRecPeriodNo = mskDate(CA_RECEIVE_DATE).tag
   strDocType = EncodeDocType(cboDocType.listindex)
   strRemark = IIf(Trim$(txtRemark.Text) = "", "", txtRemark.Text)
   strSellerName = IIf(Trim$(txtSellerName.Text) = "", "", txtSellerName.Text)
   strSellerAddress = IIf(Trim$(txtSellerAddress.Text) = "", "", txtSellerAddress.Text)
   strSellerTelNo = IIf(Trim$(txtSellerTelNo.Text) = "", "", txtSellerTelNo.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "REG_SURVEY_DOC_ID", strRegSurveyDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", strDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_TYPE", strDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_NAME", strSellerName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_ADDRESS", strSellerAddress) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_TEL_NO", strSellerTelNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", mBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_METHOD", mReceiveMethod) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REC_PERIOD_NO", StrRecPeriodNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", pServiceOption) Then GoTo BEFORE_EXIT
   
   If pServiceOption = "1" Then
      lngRecordCount = 0
      For i = 1 To mCArray.ItemCount
         strRegSurveyDocDID = mCArray(i, GCOL.C_REG_SURVEY_DOC_D_ID)
         strAssetSurveyID = mCArray(i, GCOL.C_ASSET_SURVEY_ID)
         strUsefulLife = UnFormat_Number(mCArray(i, GCOL.C_USEFUL_LIFE), 0)
         strQuantity = UnFormat_Number(mCArray(i, GCOL.C_QUANTITY), 0)
         strPrice = UnFormat_Number(mCArray(i, GCOL.C_PRICE))
         strProperty = mCArray(i, GCOL.C_PROPERTY_DESC)
         strModel = mCArray(i, GCOL.C_MODEL)
         strMakeID = mCArray(i, GCOL.C_MAKE_ID)
         
         lngRecordCount = lngRecordCount + 1
         
         If Not SASDAddVar_Array(gSaSc, lngSin, "REG_SURVEY_DOC_D_ID", strRegSurveyDocDID, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "ASSET_SURVEY_ID", strAssetSurveyID, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "USEFUL_LIFE", strUsefulLife, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "PROPERTY_DESC", strProperty, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "MODEL_DESC", strModel, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "MAKE_ID", strMakeID, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "PRICE", strPrice, i - 1) Then GoTo BEFORE_EXIT
   
         
         lngSurveyNoRecordCnt = 0
         Set mCArrayOffEq = mOffEqCollection(mCArray(i, GCOL.C_KEY))
         For j = 1 To mCArrayOffEq.ItemCount
            strSeqNo = mCArrayOffEq(j, GCOL_2.C_2_SEQUENCE)
            strSurveyNo = mCArrayOffEq(j, GCOL_2.C_2_SURVEY_TYPE_CODE) & "-" & mCArrayOffEq(j, GCOL_2.C_2_SURVEY_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_RUNNING_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_YEAR)
            
            If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SEQ_NO", strSeqNo, i - 1, j - 1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SURVEY_NO", strSurveyNo, i - 1, j - 1) Then GoTo BEFORE_EXIT
            
            lngSurveyNoRecordCnt = lngSurveyNoRecordCnt + 1
         Next j
         
         strSurveyNoRecordCnt = Trim$(CStr(lngSurveyNoRecordCnt))
         
         If Not SASDAddVar_Array(gSaSc, lngSin, "SURVEY_NO_RECORD_CNT", strSurveyNoRecordCnt, i - 1) Then
            GoTo BEFORE_EXIT
         End If
      Next i

   ElseIf pServiceOption = "2" Then
      lngRecordCount = 1
      strRegSurveyDocDID = mCArray(grdData.row, GCOL.C_REG_SURVEY_DOC_D_ID)
      If Not SASDAddVar_Array(gSaSc, lngSin, "REG_SURVEY_DOC_D_ID", strRegSurveyDocDID, 0) Then GoTo BEFORE_EXIT
   
      lngSurveyNoRecordCnt = 0
      Set mCArrayOffEq = mOffEqCollection(mCArray(grdData.row, GCOL.C_KEY))
      For j = 1 To mCArrayOffEq.ItemCount
         strSeqNo = mCArrayOffEq(j, GCOL_2.C_2_SEQUENCE)
         strSurveyNo = mCArrayOffEq(j, GCOL_2.C_2_SURVEY_TYPE_CODE) & "-" & mCArrayOffEq(j, GCOL_2.C_2_SURVEY_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_RUNNING_NO) & "-" & mCArrayOffEq(j, GCOL_2.C_2_YEAR)
         strSurveyID = mCArrayOffEq(j, GCOL_2.C_2_SURVEY_ID)
   
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SEQ_NO", strSeqNo, 0, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SURVEY_NO", strSurveyNo, 0, j - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, lngSin, "SURVEY_ID", strSurveyID, 0, j - 1) Then GoTo BEFORE_EXIT
   
         lngSurveyNoRecordCnt = lngSurveyNoRecordCnt + 1
      Next j
   
      strSurveyNoRecordCnt = Trim$(CStr(lngSurveyNoRecordCnt))
   
      If Not SASDAddVar_Array(gSaSc, lngSin, "SURVEY_NO_RECORD_CNT", strSurveyNoRecordCnt, 0) Then
         GoTo BEFORE_EXIT
      End If
   End If


   strRecordCnt = Trim$(CStr(lngRecordCount))
   If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", strRecordCnt) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT
      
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
   
   A4_UpdRegSurveyDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "A4_UpdRegSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "A4_UpdRegSurveyDoc", gErrhandler.LastErrMsg
End Function

Private Function DeleteRegSurveyDoc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strRegSurveyDocID As String
   
   DeleteRegSurveyDoc = False
   
   strServiceName = "A4_DelRegSurveyDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strRegSurveyDocID = mRegSurveyDocID
   
   If Not SASDAddVar(gSaSc, lngSin, "REG_SURVEY_DOC_ID", strRegSurveyDocID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
   DeleteRegSurveyDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteRegSurveyDoc")
   Err.Raise gErrhandler.LastErrNo, "DeleteRegSurveyDoc", gErrhandler.LastErrMsg
End Function

Private Function ConfirmRegAssetDoc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strRegAssetDocID As String
   Dim strOrgID As String
   
   ConfirmRegAssetDoc = False
   
   strServiceName = "A4_ConfRegAssetDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   strRegAssetDocID = mRegSurveyDocID
   strOrgID = gUser.ORG_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REG_ASSET_DOC_ID", strRegAssetDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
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
   
   Dim strRegAssetDocID As String
   
   CancelConfirmRegAssetDoc = False
   
   strServiceName = "A4_CancelRegAssetDoc"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strRegAssetDocID = mRegSurveyDocID
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REG_ASSET_DOC_ID", strRegAssetDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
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
   
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_CODE", txtMakeCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", "S") Then GoTo BEFORE_EXIT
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
      
      Call .SetValue(MAKE_COL.COL_MAKE_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(MAKE_COL.COL_MAKE_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(MAKE_COL.COL_MAKE_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(MAKE_COL.COL_USE_FLAG, "USE_FLAG")
      Call .SetValue(MAKE_COL.COL_REMARK, "REMARK")
      Call .SetValue(MAKE_COL.COL_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(MAKE_COL.COL_CREATE_USER, "CREATE_USER")
      Call .SetValue(MAKE_COL.COL_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(MAKE_COL.COL_UPDATE_USER, "UPDATE_USER")
      
      For i = 1 To rowCount
         pData(MAKE_COL.COL_SEQ) = Format_Number(i, 0)
         pData(MAKE_COL.COL_MAKE_ID) = .GetValue(MAKE_COL.COL_MAKE_ID)
         pData(MAKE_COL.COL_MAKE_CODE) = .GetValue(MAKE_COL.COL_MAKE_CODE)
         pData(MAKE_COL.COL_MAKE_NAME) = .GetValue(MAKE_COL.COL_MAKE_NAME)
         pData(MAKE_COL.COL_USE_FLAG) = .GetValue(MAKE_COL.COL_USE_FLAG)
         pData(MAKE_COL.COL_REMARK) = .GetValue(MAKE_COL.COL_REMARK)
         pData(MAKE_COL.COL_CREATE_DATETIME) = ThaiDate(.GetValue(MAKE_COL.COL_CREATE_DATETIME))
         pData(MAKE_COL.COL_CREATE_USER) = .GetValue(MAKE_COL.COL_CREATE_USER)
         pData(MAKE_COL.COL_UPDATE_DATETIME) = ThaiDate(.GetValue(MAKE_COL.COL_UPDATE_DATETIME))
         pData(MAKE_COL.COL_UPDATE_USER) = .GetValue(MAKE_COL.COL_UPDATE_USER)
         
         txtMakeCode.Text = pData(MAKE_COL.COL_MAKE_CODE)
         txtMakeCode.tag = pData(MAKE_COL.COL_MAKE_ID)
         txtMakeName.Text = pData(MAKE_COL.COL_MAKE_NAME)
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

Private Function GetTermsStatusName(mTermsStatus As String) As String
   If mTermsStatus = "N" Then
        GetTermsStatusName = "ยังไม่กำหนดหมายเลขครุภัณฑ์"
   ElseIf mTermsStatus = "P" Then
        GetTermsStatusName = "กำหนดหมายเลขครุภัณฑ์แล้วบางส่วน"
   Else
        GetTermsStatusName = ""
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetTermsStatusName")
   Err.Raise gErrhandler.LastErrNo, "GetTermsStatusName", gErrhandler.LastErrMsg
End Function

