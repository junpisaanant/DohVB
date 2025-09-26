VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS238 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdConsign 
      Caption         =   "ตรวจรับ"
      Height          =   375
      Left            =   1380
      TabIndex        =   4
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   9000
      TabIndex        =   6
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7620
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3240
      TabIndex        =   14
      Top             =   7800
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1860
      TabIndex        =   13
      Top             =   7800
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   480
      TabIndex        =   12
      Top             =   7800
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   15
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   60
         TabIndex        =   36
         Top             =   6300
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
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
            Left            =   3480
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   60
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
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
            Left            =   6420
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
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
            Left            =   9480
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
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
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   44
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label35 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8520
            TabIndex        =   43
            Top             =   60
            Width           =   915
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   41
            Top             =   60
            Width           =   555
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเครื่องจักร"
         Height          =   2115
         Left            =   705
         TabIndex        =   24
         Top             =   3945
         Visible         =   0   'False
         Width           =   9915
         Begin EMS.SmartTextBox SmartTextBox3 
            Height          =   315
            Left            =   1680
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   420
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox SmartTextBox4 
            Height          =   315
            Left            =   2880
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   420
            Width           =   6555
            _ExtentX        =   11562
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox SmartTextBox5 
            Height          =   315
            Left            =   1680
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   780
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox SmartTextBox6 
            Height          =   315
            Left            =   2880
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   780
            Width           =   6555
            _ExtentX        =   11562
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox SmartTextBox7 
            Height          =   315
            Left            =   1680
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1500
            Width           =   2970
            _ExtentX        =   5239
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtLocation_id 
            Height          =   315
            Index           =   1
            Left            =   1680
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   1140
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtLocation_name 
            Height          =   315
            Index           =   1
            Left            =   2880
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   1140
            Width           =   6555
            _ExtentX        =   11562
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   600
            TabIndex        =   35
            Top             =   420
            Width           =   1005
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยี่ห้อเครื่องจักร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   600
            TabIndex        =   34
            Top             =   780
            Width           =   1020
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทะเบียนเครื่องจักร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   300
            TabIndex        =   33
            Top             =   1500
            Width           =   1305
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สมรรถนะเครื่องจักร"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   240
            TabIndex        =   32
            Top             =   1140
            Width           =   1395
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "โอนย้ายหน่วยงาน"
         Height          =   2430
         Left            =   600
         TabIndex        =   20
         Top             =   1305
         Width           =   10530
         Begin EMS.SmartTextBox txtNew_Org_code 
            Height          =   315
            Left            =   1740
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   720
            Width           =   1155
            _ExtentX        =   2037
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
         Begin EMS.SmartTextBox txtNew_Org_name 
            Height          =   315
            Left            =   2925
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   720
            Width           =   7365
            _ExtentX        =   12991
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtOld_Org_code 
            Height          =   315
            Left            =   1740
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   360
            Width           =   1155
            _ExtentX        =   2037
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
         Begin EMS.SmartTextBox txtOld_Org_name 
            Height          =   315
            Left            =   2925
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   360
            Width           =   7365
            _ExtentX        =   12991
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1740
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   1080
            Width           =   8550
            _ExtentX        =   15081
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtRemark_Receive 
            Height          =   315
            Left            =   1740
            TabIndex        =   2
            Top             =   1755
            Width           =   8550
            _ExtentX        =   15081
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
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุของผู้รับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   51
            Top             =   1800
            Width           =   1230
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุของผู้โอน เช่น เหตุผลการย้าย, อุปกรณ์ติดรถ ฯลฯ"
            ForeColor       =   &H00000000&
            Height          =   660
            Left            =   30
            TabIndex        =   50
            Top             =   1080
            Width           =   1680
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จากหน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   750
            TabIndex        =   47
            Top             =   360
            Width           =   960
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงหน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   840
            TabIndex        =   23
            Top             =   720
            Width           =   870
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   780
         Left            =   660
         TabIndex        =   16
         Top             =   405
         Width           =   10230
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   6855
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   450
            Width           =   315
         End
         Begin VB.CommandButton cmdDate2 
            Height          =   300
            Index           =   0
            Left            =   6855
            Style           =   1  'Graphical
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   75
            Visible         =   0   'False
            Width           =   315
         End
         Begin VB.CommandButton cmdDoc_no 
            Caption         =   "..."
            Height          =   300
            Left            =   3600
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   75
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDoc_no 
            Height          =   315
            Left            =   1695
            TabIndex        =   0
            Top             =   75
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Left            =   5535
            TabIndex        =   1
            Top             =   450
            Width           =   1260
            _ExtentX        =   2223
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDoh_no 
            Height          =   300
            Left            =   1695
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   450
            Width           =   1890
            _ExtentX        =   3334
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            MaxLength       =   18
            Mask            =   "##-#####-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDoc_date 
            Height          =   315
            Left            =   5535
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   60
            Width           =   1260
            _ExtentX        =   2223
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
         Begin EMS.SmartTextBox txtTrans_date 
            Height          =   315
            Left            =   8715
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   75
            Width           =   1260
            _ExtentX        =   2223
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
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่โอนย้าย"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   2
            Left            =   7320
            TabIndex        =   54
            Top             =   120
            Width           =   1320
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่รับเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   1
            Left            =   3990
            TabIndex        =   48
            Top             =   495
            Width           =   1485
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   4110
            TabIndex        =   19
            Top             =   120
            Width           =   1365
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบโอนย้าย"
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   0
            Left            =   480
            TabIndex        =   18
            Top             =   120
            Width           =   1155
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   15
            TabIndex        =   17
            Top             =   480
            Width           =   1635
         End
      End
   End
End
Attribute VB_Name = "frmEMSS238"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS238"
Private Const SCREEN_ID = "EMSS238"
Private Const TITLE_NAME = "การรับโอนเครื่องจักรกล"
Private Const CONST_OPTION = "2"

Private BUDGET_EQUIP_TYPE As String
Private mSCREEN_NO As String
Private ORG_ID As String
Private Org_Center As String

Private mTRANS_ID As String
Private mDOH_ID As String
Private mFROM_ORG_ID As String
Private mTO_ORG_ID As String
Private mFLAG_REC As String

Private iMode As Enum_ScrMode

Private Sub cmdConsign_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   Call SetMode_Button(iMode)
   Call SetButton(iMode)
   mLock.UnlockUI: If mskDate.Enabled Then mskDate.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConsign_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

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

Private Sub cmdDoc_no_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call MyCmdDoc_noClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoc_no_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyCmdDoc_noClick() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS236

   Set frm = New frmEMSS236
   frm.letOption = CONST_OPTION
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      txtDoc_no.Text = frm.gDOC_NO
      Call GetTransEquip
   End If
   Unload frm
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdDoc_noClick")
   Err.Raise gErrhandler.LastErrNo, "MyCmdDoc_noClick", gErrhandler.LastErrMsg
End Function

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call MycmdSave_Click
   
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

Private Function MycmdSave_Click() As Boolean
On Error GoTo ErrHandle

   MycmdSave_Click = False

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not InsertData Then GoTo BEFORE_EXIT
   Call GetTransEquip
   
   MycmdSave_Click = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSave_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSave_Click", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   Call MyCmdDoc_noClick
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdSearch.tag = "SEARCH"
   cmdDoc_no.tag = "SEARCH"
   cmdConsign.tag = "RECEIVE"
   Call InitForm_Style(Me, True, True, True)
   
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDoh_no.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      mskDoh_no.Mask = gConstMachineMask8
   End If
   
   
   iMode = Initial
   Call SetMode_Button(iMode)
   Call SetButton(iMode)
   BUDGET_EQUIP_TYPE = gSelectBudget
   ORG_ID = gUser.ORG_ID
   Org_Center = gUser.Org_Center
    
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
  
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   If Trim$(txtDoc_no.Text) = "" Then
      iMode = Ready
      Call SetMode_Button(iMode)
      Call SetButton(iMode)
      mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   Else
      Call GetTransEquip
      mskDate.Text = gConstMskDate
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
'   Set frmEMSS128 = Nothing
'   Set frmEMSS229 = Nothing
'   Set frmEMSS236 = Nothing
   Set frmEMSS238 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

Private Sub txtNew_Org_code_Change()
On Error GoTo ErrHandle

   txtNew_Org_name.Text = ""
   mTO_ORG_ID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNew_Org_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_no_Change()
On Error GoTo ErrHandle

   If iMode <> Add Then
      Call ClearField_NonClear_Docno
      iMode = Initial
      Call SetMode_Button(iMode)
      Call SetButton(iMode)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDoc_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_no_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtDoc_no.Text) = "" Then GoTo BEFORE_EXIT
   If iMode = Add Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not CheckKeyDown_Permission(cmdDoc_no.tag, KeyCode) Then GoTo BEFORE_EXIT
      Call GetTransEquip
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_KeyDown")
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

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   cmdCancel.Left = 10380
   cmdSave.Left = 8980

   Select Case p_iActMode

      Case Initial
      
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.ForeColor = &H0&
               If obj.Name = txtRemark_Receive.Name Then
                  obj.ForeColor = &H808080
                  obj.Locked = True
               ElseIf obj.Name = txtDoc_no.Name Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = mskDate.Name Then
                  obj.Enabled = False
                  obj.Text = "__/__/____"
               ElseIf obj.Name = mskDoh_no.Name Then
                  obj.Enabled = False
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     obj.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     obj.Text = gConstMachineFormat8
                  End If
               End If
            End If
         Next obj
         cmdDoc_no.Enabled = cBoolTag(cmdDoc_no.tag)
         cmdDate.Enabled = False
         cmdConsign.Enabled = False
         
      Case Add
      
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.ForeColor = &H0&
               If obj.Name = txtRemark_Receive.Name Then
                  obj.Locked = False
               ElseIf obj.Name = txtDoc_no.Name Then
                  obj.ForeColor = &H808080
                  obj.Locked = True
               End If
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = mskDate.Name Then
                  obj.Enabled = True
               ElseIf obj.Name = mskDoh_no.Name Then
                  obj.Enabled = True
               End If
            End If
         Next obj
         cmdDoc_no.Enabled = False
         cmdDate.Enabled = True
         mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
         cmdConsign.Enabled = False
         
      Case Ready
      
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.ForeColor = &H0&
               If obj.Name = txtRemark_Receive.Name Then
                  obj.ForeColor = &H808080
                  obj.Locked = True
               ElseIf obj.Name = txtDoc_no.Name Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is MaskEdBox Then
               If obj.Name = mskDate.Name Then
                  obj.Enabled = False
               ElseIf obj.Name = mskDoh_no.Name Then
                  obj.Enabled = False
               End If
            End If
         Next obj
         cmdDoc_no.Enabled = cBoolTag(cmdDoc_no.tag)
         cmdDate.Enabled = False
         cmdConsign.Enabled = cBoolTag(cmdConsign.tag)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
          obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate.Name Then
            obj.Text = "__/__/____"
         ElseIf obj.Name = mskDoh_no.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
            obj.tag = ""
         ElseIf obj.Name = txtNew_Org_code.Name Then
            obj.Text = gConstOrgFormat
         End If
      End If
   Next obj
   
   mTRANS_ID = "": mDOH_ID = ""
   mFROM_ORG_ID = "": mTO_ORG_ID = ""
   mFLAG_REC = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_NonClear_Docno()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If obj.Name <> txtDoc_no.Name Then
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate.Name Then
            obj.Text = "__/__/____"
         ElseIf obj.Name = mskDoh_no.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
            obj.tag = ""
         ElseIf obj.Name = txtNew_Org_code.Name Then
            obj.Text = gConstOrgFormat
         End If
      End If
   Next obj
   mTRANS_ID = "": mDOH_ID = ""
   mFROM_ORG_ID = "": mTO_ORG_ID = ""
   mFLAG_REC = ""
   
   mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_DocNo")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_DocNo", gErrhandler.LastErrMsg
End Sub

Private Sub GetTransEquip()
On Error GoTo ErrHandle
Dim obj As control

   If Trim$(txtDoc_no.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1(0).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_GetTransEquip Then Call ClearField_NonClear_Docno: GoTo BEFORE_EXIT
   
   If mFLAG_REC = gSTATUS_OK Then
      iMode = Initial
      Call SetMode(Me, iMode)
      For Each obj In Me
         If TypeOf obj Is SmartTextBox Then
            obj.ForeColor = &H0&
            If obj.Name = txtRemark.Name Then
               obj.ForeColor = &H808080
               obj.Locked = True
            ElseIf obj.Name = txtDoc_no.Name Then
                  obj.Locked = False
            End If
         End If
         If TypeOf obj Is MaskEdBox Then
            obj.Enabled = False
         End If
      Next obj
      cmdDoc_no.Enabled = cBoolTag(cmdDoc_no.tag)
      cmdDate.Enabled = False
      cmdConsign.Enabled = False
   Else
      iMode = Ready
      Call SetMode_Button(iMode)
      Call SetButton(iMode)
      mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetTransEquip")
   Err.Raise gErrhandler.LastErrNo, "GetTransEquip", gErrhandler.LastErrMsg
End Sub

Private Function LoadData_GetTransEquip() As Boolean
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDOC_NO As String

LoadData_GetTransEquip = False
   
   sDOC_NO = Trim$(txtDoc_no.Text)
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", CONST_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
'   rcode = gSASc.CallService("E2_GetTransEquip", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_GetTransEquip" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_GetTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , Label1(0).Caption) Then GoTo BEFORE_EXIT

   'Output Data
   mTRANS_ID = gSASc.SASDGetValue(rcode, "TRANS_ID")  'รหัสอ้างอิงการโอนย้ายเครื่องจักร
   txtTrans_date.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "TRANS_DATE")) 'รหัสอ้างอิงการโอนย้ายเครื่องจักร
   txtDoc_date.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "DOC_DATE"))       ' วันที่จัดทำ
   mDOH_ID = gSASc.SASDGetValue(rcode, "DOH_ID")  ' รหัสอ้างอิงหมายเลขเครื่องจักร
   mskDoh_no.Text = Format_Machine(gSASc.SASDGetValue(rcode, "DOH_NO"))    ' หมายเลขเครื่องจักร
   mFLAG_REC = gSASc.SASDGetValue(rcode, "FLAG_REC")
   If Trim$(mFLAG_REC) = gSTATUS_OK Then
      mskDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "REC_DATE"))  ' วันที่รับเครื่องจักร
   End If
   mFROM_ORG_ID = gSASc.SASDGetValue(rcode, "FROM_ORG_ID")  ' รหัสอ้างอิงหน่วยงานที่โอนย้าย
   txtOld_Org_code.Text = Format_Org(gSASc.SASDGetValue(rcode, "TRANS_ORG")) ' รหัสหน่วยงานที่โอนย้าย
   txtOld_Org_name.Text = gSASc.SASDGetValue(rcode, "TRANS_NAME")  ' ชื่อหน่วยงานที่โอนย้าย
   mTO_ORG_ID = gSASc.SASDGetValue(rcode, "TO_ORG_ID")  ' รหัสอ้างอิงหน่วยงานที่รับโอน
   txtNew_Org_code.Text = Format_Org(gSASc.SASDGetValue(rcode, "REC_ORG")) ' รหัสหน่วยงานที่รับโอน
   txtNew_Org_name.Text = gSASc.SASDGetValue(rcode, "REC_NAME")  ' ชื่อหน่วยงานที่รับโอน
   txtRemark.Text = gSASc.SASDGetValue(rcode, "REMARK")  '   หมายเหตุ การโอนย้าย
   txtRemark_Receive.Text = gSASc.SASDGetValue(rcode, "CAUSE_REC")   '   หมายเหตุ การรับโอน
   txtCreateUser.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))

   LoadData_GetTransEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_GetTransEquip")
   Err.Raise gErrhandler.LastErrNo, "LoadData_GetTransEquip", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Trim$(txtDoc_no.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1(0).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDoc_no.Enabled Then txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate.Text = "__/__/____" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label2(1).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_MaskEd(mskDate, Label2(1).Caption, True) Then
      mLock.UnlockUI: If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   If DateCompare(Trim$(mskDate.Text), Trim$(txtDoc_date.Text)) > 0 Then
      Call GetResMsg(0, "ข้อมูล" & Label2(1).Caption & "น้อยกว่า" & Label2(0).Caption & "ไม่ได้โปรดระบุใหม่" _
         , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim iServiceOption As Long
Dim s As String

Dim pCode As Long
Dim pMsg As String
Dim pMsgDetail As String
Dim sDOC_NO As String
Dim sTRANS_ID As String
Dim sREC_DATE As String
Dim sTRANS_DATE As String
Dim sDOH_ID As String
Dim sTO_ORG_ID As String
Dim sCAUSE_REC As String

   InsertData = False

   sTRANS_ID = Trim$(mTRANS_ID)
   sREC_DATE = Trim$(DateDMY2YMD(Trim$(mskDate.Text)))
   sDOH_ID = Trim$(mDOH_ID)
   sCAUSE_REC = Trim$(txtRemark_Receive.Text)
   
   pSASD = gSASc.SASDAlloc

   For iServiceOption = 1 To 2
      'Input Data
      If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", iServiceOption) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TRANS_ID", sTRANS_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "REC_DATE", sREC_DATE) Then GoTo BEFORE_EXIT
      If Trim$(sCAUSE_REC) <> "" Then
         If Not SASDAddVar(gSASc, pSASD, "CAUSE_REC", sCAUSE_REC) Then GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, pSASD, "DOH_ID", sDOH_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", ORG_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT
   
      If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
      If Not CallService(gSASc, "E2_RecTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
      
      If iServiceOption = 1 Then
         s = gSASc.SASDGetValue(rcode, "SHOW_CONFIRM_DIALOG")
         If s = "Y" Then
            s = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
            If MsgBox(s, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
               GoTo BEFORE_EXIT
            End If
            GoTo END_LOOP
         End If
      End If
      
      'Check data
      pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
      pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
      pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
      
      If pMsg <> "" Then
         mLock.UnlockUI
         If InStr(pMsg, "DOC_NO") > 0 Then
            If txtDoc_no.Enabled Then txtDoc_no.SetFocus
         ElseIf InStr(pMsg, "REC_DATE") > 0 Then
            If mskDate.Enabled Then mskDate.SetFocus
         End If
      End If
      
      If pCode <> 0 Then
         Select Case val(pCode)
            Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
               gDetail = pMsg
               Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
               GoTo BEFORE_EXIT
            Case RET_DUPLICATE_DATA ' 1003
               gDetail = pMsg
               Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
               GoTo BEFORE_EXIT
            Case RET_DATA_NOT_FOUND ' 1004
               gDetail = pMsg
               MsgBox GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION
            Case RET_INVALID_PRECONDITION ' 1005
               gDetail = pMsg
               Call MsgBox(GetMsg(No_Data_Match, Label1(0).Caption, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
               GoTo BEFORE_EXIT
            Case Else
               gDetail = pMsg
               MsgBox GetMsg(Add_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
               GoTo BEFORE_EXIT
         End Select
      End If
      Exit For
END_LOOP:
   Next iServiceOption

   InsertData = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Sub SetMode_Button(pMode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim ctl As control
   Dim strName As String
   Dim blnPermission As Boolean
   
   For Each ctl In Me
      With ctl
         strName = .Name
         If TypeOf ctl Is CommandButton Then
            blnPermission = cBoolTag(.tag)
            If pMode = Initial Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdConsign"
                     .Visible = True
                     .Enabled = False And blnPermission
                  Case "cmdSearch"
                     .Visible = True
                     .Enabled = True And blnPermission
                  Case "cmdSave"
                     .Visible = False
                     .Enabled = False
                  Case "cmdCancel"
                     .Visible = False
                     .Enabled = False
                  Case "cmdExit"
                     .Visible = True
                     .Enabled = True
               End Select
            ElseIf pMode = Add Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdConsign"
                     .Visible = True
                     .Enabled = False
                  Case "cmdSearch"
                     .Visible = False
                     .Enabled = False
                  Case "cmdSave"
                     .Visible = True
                     .Enabled = True
                     .Left = 8980
                  Case "cmdCancel"
                     .Visible = True
                     .Enabled = True
                     .Left = 10380
                  Case "cmdExit"
                     .Visible = False
                     .Enabled = False
               End Select
            ElseIf pMode = Ready Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               Select Case strName
                  Case "cmdConsign"
                     .Visible = True
                     .Enabled = True And blnPermission
                  Case "cmdSearch"
                     .Visible = True
                     .Enabled = True And blnPermission
                  Case "cmdSave"
                     .Visible = False
                     .Enabled = False
                  Case "cmdCancel"
                     .Visible = False
                     .Enabled = False
                  Case "cmdExit"
                     .Visible = True
                     .Enabled = True
               End Select 'Select Case strName
            End If 'If pMode = modeView Then
            
         ElseIf TypeOf ctl Is GridEX Then 'If TypeOf ctl Is CommandButton Then
            If Left$(strName, 7) = "grdData" Then ' ถ้ามีการแก้ไขรบกวนแจ้งให้ทราบโดยทั่วกัน  NO CHANGE
               If pMode = Add Then
                  .Enabled = False
               ElseIf pMode = edit Then
                  .Enabled = False
               ElseIf pMode = Initial Then
                  .Enabled = True
               ElseIf pMode = Ready Then
                  .Enabled = True
               End If 'If pMode = Add Then
            End If 'If Left$(strName) = "grdData" Then
         End If 'If TypeOf ctl Is CommandButton Then
      End With 'With ctl
   Next ctl
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode_Button")
   Err.Raise gErrhandler.LastErrNo, "SetMode_Button", gErrhandler.LastErrMsg
End Sub

Private Sub txtRemark_Receive_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark_Receive)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_Receive_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
