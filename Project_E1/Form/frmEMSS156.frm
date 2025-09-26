VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS156 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7590
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15150
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7590
   ScaleWidth      =   15150
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAdj 
      Caption         =   "ส่งข้อมูลปรับปรุงค่าเสื่อมราคา"
      Height          =   375
      Left            =   5600
      TabIndex        =   11
      Top             =   6720
      Width           =   2535
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8880
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   90
         TabIndex        =   56
         Top             =   6120
         Width           =   11535
         Begin EMS.SmartTextBox txtCreate 
            Height          =   315
            Left            =   600
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreate_Date 
            Height          =   315
            Left            =   3600
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdate 
            Height          =   315
            Left            =   6480
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdate_Date 
            Height          =   315
            Left            =   9480
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label12 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   90
            TabIndex        =   64
            Top             =   120
            Width           =   495
         End
         Begin VB.Label Label11 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   63
            Top             =   120
            Width           =   735
         End
         Begin VB.Label Label10 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5760
            TabIndex        =   62
            Top             =   120
            Width           =   735
         End
         Begin VB.Label Label9 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8520
            TabIndex        =   61
            Top             =   120
            Width           =   975
         End
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2430
         TabIndex        =   3
         Top             =   1020
         Width           =   7215
         _ExtentX        =   12726
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   4500
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin EMS.SmartTextBox txtConNo 
         Height          =   315
         Left            =   2430
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   630
         Width           =   2040
         _ExtentX        =   3598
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
      Begin VB.CommandButton cmdDate 
         Enabled         =   0   'False
         Height          =   300
         Index           =   3
         Left            =   7110
         Style           =   1  'Graphical
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   645
         Visible         =   0   'False
         Width           =   315
      End
      Begin VB.CommandButton cmdConNo 
         Caption         =   "..."
         Height          =   300
         Left            =   4500
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   4860
         Left            =   135
         TabIndex        =   19
         Top             =   1485
         Width           =   11475
         Begin VB.Frame Frame4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดเครื่องจักรกล"
            Height          =   2940
            Left            =   90
            TabIndex        =   28
            Top             =   0
            Width           =   11175
            Begin VB.CommandButton cmdRent 
               Caption         =   "..."
               Height          =   300
               Left            =   2505
               Style           =   1  'Graphical
               TabIndex        =   69
               TabStop         =   0   'False
               Top             =   2160
               Width           =   375
            End
            Begin EMS.SmartTextBox txtCount 
               Height          =   315
               Left            =   1740
               TabIndex        =   54
               TabStop         =   0   'False
               Top             =   2520
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   1
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtEng_id 
               Height          =   315
               Left            =   1740
               TabIndex        =   29
               TabStop         =   0   'False
               Top             =   360
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtEng_name 
               Height          =   315
               Left            =   2505
               TabIndex        =   30
               TabStop         =   0   'False
               Top             =   360
               Width           =   8490
               _ExtentX        =   14975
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
            Begin EMS.SmartTextBox txtCap_id 
               Height          =   315
               Left            =   1740
               TabIndex        =   31
               TabStop         =   0   'False
               Top             =   720
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   1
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
               Left            =   2505
               TabIndex        =   32
               TabStop         =   0   'False
               Top             =   720
               Width           =   8490
               _ExtentX        =   14975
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
            Begin EMS.SmartTextBox txtMake_id 
               Height          =   315
               Left            =   1740
               TabIndex        =   33
               TabStop         =   0   'False
               Top             =   1080
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               MaxValue        =   0
               MaxLength       =   3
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
               Left            =   2505
               TabIndex        =   34
               TabStop         =   0   'False
               Top             =   1080
               Width           =   8490
               _ExtentX        =   14975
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
            Begin EMS.SmartTextBox txtModel_name 
               Height          =   315
               Left            =   2505
               TabIndex        =   35
               TabStop         =   0   'False
               Top             =   1440
               Width           =   8490
               _ExtentX        =   14975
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
            Begin EMS.SmartTextBox txtModel_id 
               Height          =   315
               Left            =   1740
               TabIndex        =   36
               TabStop         =   0   'False
               Top             =   1440
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtRent_nameOld 
               Height          =   315
               Left            =   2505
               TabIndex        =   66
               TabStop         =   0   'False
               Top             =   1800
               Width           =   8490
               _ExtentX        =   14975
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
            Begin EMS.SmartTextBox txtRent_idOld 
               Height          =   315
               Left            =   1740
               TabIndex        =   67
               TabStop         =   0   'False
               Top             =   1800
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtRent_nameNew 
               Height          =   315
               Left            =   2925
               TabIndex        =   70
               TabStop         =   0   'False
               Top             =   2160
               Width           =   8070
               _ExtentX        =   14235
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
            Begin EMS.SmartTextBox txtRent_idNew 
               Height          =   315
               Left            =   1770
               TabIndex        =   71
               Top             =   2160
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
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
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "กลุ่มเครื่องจักรกล(ใหม่)"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   90
               TabIndex        =   72
               Top             =   2160
               Width           =   1605
            End
            Begin VB.Label Label72 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "กลุ่มเครื่องจักรกล(เดิม)"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   105
               TabIndex        =   68
               Top             =   1800
               Width           =   1590
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "คัน/เครื่อง"
               Height          =   195
               Left            =   2550
               TabIndex        =   55
               Top             =   2565
               Width           =   735
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "จำนวน"
               Height          =   195
               Left            =   1155
               TabIndex        =   53
               Top             =   2520
               Width           =   495
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "รหัสเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   8
               Left            =   465
               TabIndex        =   40
               Top             =   360
               Width           =   1200
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "ยี่ห้อเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   390
               TabIndex        =   39
               Top             =   1080
               Width           =   1275
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "รุ่นเครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   390
               TabIndex        =   38
               Top             =   1440
               Width           =   1275
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "รหัสสมรรถนะ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   390
               TabIndex        =   37
               Top             =   720
               Width           =   1275
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            Height          =   1425
            Left            =   120
            TabIndex        =   20
            Top             =   3120
            Width           =   11175
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   1
               Left            =   5430
               Style           =   1  'Graphical
               TabIndex        =   49
               TabStop         =   0   'False
               Top             =   240
               Width           =   315
            End
            Begin VB.CommandButton cmdDate 
               Enabled         =   0   'False
               Height          =   300
               Index           =   0
               Left            =   3735
               Style           =   1  'Graphical
               TabIndex        =   21
               TabStop         =   0   'False
               Top             =   240
               Width           =   315
            End
            Begin EMS.SmartTextBox txtCostFrom 
               Height          =   315
               Left            =   7560
               TabIndex        =   22
               TabStop         =   0   'False
               Top             =   240
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   556
               Alignment       =   1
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   0
               Left            =   2520
               TabIndex        =   23
               TabStop         =   0   'False
               Top             =   240
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   1
               Left            =   4305
               TabIndex        =   4
               Top             =   240
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtEcoLiftDohTo 
               Height          =   315
               Left            =   6960
               TabIndex        =   5
               TabStop         =   0   'False
               Top             =   600
               Width           =   915
               _ExtentX        =   1614
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   100
               MaxLength       =   0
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
            Begin EMS.SmartTextBox txtCostTo 
               Height          =   315
               Left            =   8970
               TabIndex        =   6
               Top             =   240
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtEcoLiftMofFrom 
               Height          =   315
               Left            =   2520
               TabIndex        =   73
               TabStop         =   0   'False
               Top             =   960
               Width           =   915
               _ExtentX        =   1614
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtEcoLiftDohFrom 
               Height          =   315
               Left            =   2520
               TabIndex        =   74
               TabStop         =   0   'False
               Top             =   600
               Width           =   915
               _ExtentX        =   1614
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtEcoLiftMofTo 
               Height          =   315
               Left            =   6960
               TabIndex        =   81
               TabStop         =   0   'False
               Top             =   960
               Width           =   915
               _ExtentX        =   1614
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   100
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
            Begin VB.Label Label17 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ปี"
               Height          =   255
               Left            =   8040
               TabIndex        =   84
               Top             =   990
               Width           =   195
            End
            Begin VB.Label Label16 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ปี"
               Height          =   255
               Left            =   8040
               TabIndex        =   83
               Top             =   630
               Width           =   195
            End
            Begin VB.Label Label1 
               BackColor       =   &H00FFFFFF&
               Caption         =   " =>"
               Height          =   255
               Index           =   5
               Left            =   4050
               TabIndex        =   82
               Top             =   990
               Width           =   255
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "อายุการใช้งานกรมบัญชีกลาง(ใหม่)"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4440
               TabIndex        =   80
               Top             =   990
               Width           =   2385
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "อายุการใช้งานกรมทางหลวง(ใหม่)"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4440
               TabIndex        =   79
               Top             =   630
               Width           =   2310
            End
            Begin VB.Label Label82 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ปี"
               Height          =   255
               Left            =   3630
               TabIndex        =   78
               Top             =   990
               Width           =   195
            End
            Begin VB.Label Label83 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ปี"
               Height          =   255
               Left            =   3630
               TabIndex        =   77
               Top             =   630
               Width           =   195
            End
            Begin VB.Label Label84 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "อายุการใช้งานกรมบัญชีกลาง(เดิม)"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   120
               TabIndex        =   76
               Top             =   990
               Width           =   2370
            End
            Begin VB.Label Label85 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "อายุการใช้งานกรมทางหลวง(เดิม)"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   190
               TabIndex        =   75
               Top             =   630
               Width           =   2295
            End
            Begin VB.Label Label1 
               BackColor       =   &H00FFFFFF&
               Caption         =   " =>"
               Height          =   255
               Index           =   4
               Left            =   4050
               TabIndex        =   50
               Top             =   240
               Width           =   255
            End
            Begin VB.Label Label1 
               BackColor       =   &H00FFFFFF&
               Caption         =   " =>"
               Height          =   255
               Index           =   3
               Left            =   8700
               TabIndex        =   27
               Top             =   240
               Width           =   270
            End
            Begin VB.Label Label1 
               BackColor       =   &H00FFFFFF&
               Caption         =   " =>"
               Height          =   255
               Index           =   2
               Left            =   4050
               TabIndex        =   26
               Top             =   630
               Width           =   255
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "ราคาต่อหน่วย"
               Height          =   195
               Index           =   1
               Left            =   6570
               TabIndex        =   25
               Top             =   240
               Width           =   960
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "วันที่ตรวจรับ"
               Height          =   195
               Left            =   1600
               TabIndex        =   24
               Top             =   270
               Width           =   885
            End
         End
      End
      Begin VB.CommandButton cmdDate 
         Enabled         =   0   'False
         Height          =   300
         Index           =   2
         Left            =   7110
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   2400
         TabIndex        =   0
         Top             =   240
         Width           =   2040
         _ExtentX        =   3598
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   5790
         TabIndex        =   1
         Top             =   240
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   3
         Left            =   5790
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   645
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14737632
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRecieptOrder 
         Height          =   315
         Left            =   8910
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   645
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สาเหตุการปรับปรุง"
         Height          =   240
         Left            =   1080
         TabIndex        =   52
         Top             =   1020
         Width           =   1290
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   13
         Left            =   7785
         TabIndex        =   48
         Top             =   675
         Width           =   1065
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   11
         Left            =   5265
         TabIndex        =   46
         Top             =   645
         Width           =   480
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ - ปรับปรุงค่าเสื่อมราคาแล้ว"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   7500
         TabIndex        =   42
         Top             =   300
         Width           =   4080
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิงสัญญา/หนังสืออนุมัติเลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   9
         Left            =   180
         TabIndex        =   41
         Top             =   630
         Width           =   2175
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่จัดทำ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   14
         Left            =   1635
         TabIndex        =   18
         Top             =   225
         Width           =   735
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   12
         Left            =   4770
         TabIndex        =   17
         Top             =   270
         Width           =   960
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4200
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2800
      TabIndex        =   9
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1400
      TabIndex        =   8
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelSend 
      Caption         =   "ยกเลิกส่งฝ่ายบัญชี"
      Height          =   375
      Left            =   5600
      TabIndex        =   65
      Top             =   6720
      Width           =   1665
   End
End
Attribute VB_Name = "frmEMSS156"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS156"
Private Const SCREEN_ID = "EMSS156"
Private Const TITLE_NAME = "แก้ไขสัญญา/หนังสืออนุมัติรับบริจาค(ปรับปรุงค่าเสื่อมราคา)"

Private mSCREEN_NO As String

Private Const CD_DOC_DATE = 2
Private Const CD_CON_DATE = 3

Private Const CD_RECEIPT_DATE_FROM = 0
Private Const CD_RECEIPT_DATE_TO = 1
Private Const CONST_SERVICE_OPTION_ENTER = "E"
Private Const CONST_SERVICE_OPTION_SEARCH = "S"
Private iMode As Enum_ScrMode
Private BUDGET_EQUIP_TYPE As String
Private mConId As String
Private mADJID As String
Private mADJYYYYMM As String

Private mDocStatus As String
Private mUpdateEquipConFlag As String

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = Add
   Call ClearAllData
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   txtDocNo.Text = ""
   If txtEng_id.Text = "" Then
      cmdRent.enabled = False
      txtRent_idNew.Locked = True
   End If

   mLock.UnlockUI
   txtDocNo.SetFocus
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

Private Sub cmdAdj_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS195
   Set frm = New frmEMSS195
   
   If mskDate(CD_RECEIPT_DATE_TO).Text = gConstMskDate And _
      val(Trim$(txtEcoLiftDohTo.Text)) <= 0 And _
      val(Format_Number(Trim$(txtCostTo.Text), , False)) <= 0 Then
      
      Call GetResMsg(0, GetMsg(Missing_Data, " ข้อมูลการเปลี่ยนแปลงสัญญาอย่างน้อย 1 รายการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(CD_RECEIPT_DATE_TO).enabled Then mskDate(CD_RECEIPT_DATE_TO).SetFocus
      GoTo BEFORE_EXIT
      
   End If

   If mUpdateEquipConFlag = "Y" Then
      If Not ConfirmAdj Then GoTo BEFORE_EXIT
   Else
      If gAccImplementFlag And (gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code) Then
         If Not SendAdjConToAcc Then GoTo BEFORE_EXIT
      Else
         frm.ADJ_ID = mADJID
         Load frm
         frm.Show vbModal
         If frm.Cancel Then GoTo BEFORE_EXIT
         mADJYYYYMM = frm.ADJYYYYMM
      End If
   End If

   If Not LoadDataAdj(CONST_SERVICE_OPTION_ENTER) Then GoTo BEFORE_EXIT
   Call chkStatus

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdj_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SendAdjConToAcc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pMsg As String
SendAdjConToAcc = False

   pSASD = gSaSc.SASDAlloc

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_SendAdjEquipConToAcc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode, , pMsg) Then GoTo BEFORE_EXIT

   
SendAdjConToAcc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SendAdjConToAcc")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      iMode = initial
      Call ClearAllData
      
   ElseIf iMode = edit Then
      iMode = Ready
      Call ClearDataNonHeader
      Call LoadDataAdj(CONST_SERVICE_OPTION_ENTER)
      Call chkStatus
   End If
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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

Private Sub cmdCancelSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not CancelAdj Then GoTo BEFORE_EXIT
   If Not LoadDataAdj(CONST_SERVICE_OPTION_ENTER) Then GoTo BEFORE_EXIT

   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call chkStatus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS127

   Set frm = New frmEMSS127
   Load frm
   
   frm.gBUDGET_EQUIP_TYPE = gCurrBudgetEquipType

   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   txtConNo.Text = frm.gCONNO
   mConId = frm.gCONID
   
   If Not LoadDataCon_no Then
      iMode = initial
     ' Call ClearField
   Else

   End If
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If txtEng_id.Text = "" Then
      cmdRent.enabled = False
      txtRent_idNew.Locked = True
   End If
 
   
  ' If txtCon_no.enabled Then txtCon_no.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConNo_Click")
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   Else
      iMode = initial
      Call ClearAllData
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   txtDocNo.Text = ""
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If txtEng_id.Text = "" Then
      cmdRent.enabled = False
      txtRent_idNew.Locked = True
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me
   Set mLock = Nothing
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRent_Click()
   On Error GoTo ErrHandle

   Dim frm As frmEMSS139
   Dim sData As String
   Dim name As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS139
   frm.EQ_TYPE_CODE = Trim$(txtEng_id.Text)
   frm.gOPTION_STATUS = True
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
'         txtRent_idNew.Text = frm.RENT_GROUP_CODE
'         txtRent_nameNew.Text = frm.RENT_GROUP_NAME
         If frm.RENT_GROUP_CODE <> "" Then
            If Not LoadDataRent_id(txtEng_id.Text, frm.RENT_GROUP_CODE, Label13.Caption, name) Then
               mLock.UnlockUI: If txtRent_idNew.enabled Then txtRent_idNew.SetFocus
               GoTo BEFORE_EXIT
            End If
            txtRent_idNew.Text = frm.RENT_GROUP_CODE
            txtRent_nameNew.Text = name
         End If
      End If
   End If
   mLock.UnlockUI

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRent_Click")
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

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertData Then
         GoTo BEFORE_EXIT
      End If
   ElseIf iMode = edit Then
      If Not UpdateData Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   iMode = Ready
   Call LoadDataAdj(CONST_SERVICE_OPTION_ENTER)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call chkStatus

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
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdDocNo.tag = "SEARCH"
   cmdSearch.tag = "SEARCH"
   cmdAdj.tag = "ADJUST"
   cmdCancelSend.tag = "CANCEL"
   Call InitForm_Style(Me, True, True, True)
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType

   If (mUpdateEquipConFlag = "Y") Then
      cmdAdj.Caption = "ยืนยันแก้ไขข้อมูลสัญญา"
   Else
      If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
         cmdAdj.Caption = "ยืนยันปรับปรุงค่าเสื่อมราคา"
      Else
         cmdAdj.Caption = "ส่งข้อมูลปรับปรุงค่าเสื่อมราคา"
      End If
   End If
      
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   cmdDate(CD_DOC_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_CON_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_RECEIPT_DATE_FROM).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_RECEIPT_DATE_TO).Picture = LoadResPicture("CALENDAR", 0)
   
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

Private Sub ClearDataNonHeader()
On Error GoTo ErrHandle
Dim obj As control
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.name <> txtDocNo.name Then
               obj.Text = ""
            End If
         End If
         If (TypeOf obj Is ComboSelect) Then
               obj.Text = ""
         End If
         If TypeOf obj Is MaskEdBox Then
            If obj.Mask = gConstMskDateFormat Then
               obj.Text = gConstMskDate
            End If
         End If
      Next obj
      mConId = ""
      mDocStatus = ""
      mUpdateEquipConFlag = ""
      mADJYYYYMM = ""
      mADJID = ""
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDataNonHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearDataNonHeader", gErrhandler.LastErrMsg
End Sub
Private Sub ClearAllData()
On Error GoTo ErrHandle
   Call ClearDataNonHeader
   txtDocNo.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataCon_no() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim Colcount As Long
Dim lRows As Long
Dim lCols As Long
Dim bEOF As Boolean
Dim sData As String
Dim sCon_no As String
Dim sTypeMoney As String
Dim sOk As String
Dim sTaxMonth As String
Dim tmpstr As String
Dim i As Long


   LoadDataCon_no = False

  

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_ID", mConId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", txtConNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT


   If Not CallService(gSaSc, "E1_GetEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label10.Caption) Then GoTo BEFORE_EXIT



   
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)


      mConId = GetParam(sData, lCols, bEOF)
      txtConNo.Text = GetParam(sData, lCols, bEOF)
      
      tmpstr = GetParam(sData, lCols, bEOF)   ' equipCon(lRows).partReqNo
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).partReqDate
      mskDate(CD_RECEIPT_DATE_FROM).Text = ThaiDate(GetParam(sData, lCols, bEOF))
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).budgetEqType
      tmpstr = GetParam(sData, lCols, bEOF)  ' equipCon(lRows).eqMoneyTypeCode
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).refTypeCode
      txtEcoLiftMofFrom.Text = GetParam(sData, lCols, bEOF) ' equipCon(lRows).ecoLifeMof
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).ecoLifeDoh
      txtEcoLiftDohFrom.Text = GetParam(sData, lCols, bEOF) ' equipCon(lRows).ecoLifeIn
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).taxMonth
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).licenseDate
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).warrantyEffDate
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).warrantyExpDate
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).warrantyMeter
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).pcCountry
      
      txtEng_id.Text = GetParam(sData, lCols, bEOF)
      txtEng_name.Text = GetParam(sData, lCols, bEOF)
      txtMake_id.Text = GetParam(sData, lCols, bEOF)
      txtMake_name.Text = GetParam(sData, lCols, bEOF)
      txtCap_id.Text = GetParam(sData, lCols, bEOF)
      txtCap_name.Text = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).enTypeCode
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).enTypeName
      txtModel_id.Text = GetParam(sData, lCols, bEOF)
      txtModel_name.Text = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).enMakeCode
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).enMakeName
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).enModel
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).color
      txtCount.Text = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).recQTY
      txtCostFrom.Text = Format_Number(GetParam(sData, lCols, bEOF), 2, True)
      


      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).MFGYear
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).accessory
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).supDonName
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).supDonAddr
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).dealerName
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).dealerAddr
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).dimWidth
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).dimLength
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).dimHeight
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).weight
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).playLoad
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).grossWT
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).imageId
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).imageType
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).CreateUser
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).createDateTime
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).UpdateUser
      tmpstr = GetParam(sData, lCols, bEOF) 'equipCon(lRows).updateDateTime
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).eqMoneyTypeName
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).refTypeName
      mskDate(CD_CON_DATE).Text = ThaiDate(GetParam(sData, lCols, bEOF))
      txtRecieptOrder.Text = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF) 'equipCon(lRows).warrantyRemark
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).horsePower
      tmpstr = GetParam(sData, lCols, bEOF) 'equipCon(lRows).lubWarrantyEffDate
      tmpstr = GetParam(sData, lCols, bEOF) 'equipCon(lRows).lubWarrantyExpDate
      tmpstr = GetParam(sData, lCols, bEOF) ' equipCon(lRows).lubWarrantyMeter
      tmpstr = GetParam(sData, lCols, bEOF) 'equipCon(lRows).afterServiceRemark
'      แก้ไข 3/11/59
      tmpstr = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF)
      tmpstr = GetParam(sData, lCols, bEOF)
      txtRent_idOld.Text = GetParam(sData, lCols, bEOF)
      txtRent_nameOld.Text = GetParam(sData, lCols, bEOF)
      
      txtRent_idNew.Text = txtRent_idOld.Text
      txtRent_nameNew.Text = txtRent_nameOld.Text
'   สิ้นสุดแกไข 3/11/59
      mskDate(CD_RECEIPT_DATE_TO).Text = mskDate(CD_RECEIPT_DATE_FROM).Text
      txtEcoLiftMofTo.Text = txtEcoLiftMofFrom.Text
      txtEcoLiftDohTo.Text = txtEcoLiftDohFrom.Text
      txtCostTo.Text = txtCostFrom.Text
      
   LoadDataCon_no = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCon_no")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCon_no", gErrhandler.LastErrMsg
End Function


Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.name = txtRemark.name Or obj.name = txtRent_idNew.name Or _
                  obj.name = txtCostTo.name Then
                  obj.enabled = True
                  obj.Locked = True
               End If
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               cmdDate(obj.Index).enabled = False
               If obj.name = mskDate(CD_CON_DATE).name Then
                
               End If
            End If
         Next obj
         txtDocNo.Locked = False
         cmdConNo.enabled = False
         cmdDocNo.enabled = True And cBoolTag(cmdDocNo.tag)
         cmdRent.enabled = False
      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.name = txtRemark.name Or obj.name = txtRent_idNew.name Or _
                  obj.name = txtCostTo.name Then
                  
                  
                  obj.enabled = True
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               cmdDate(obj.Index).enabled = True
               If obj.name = mskDate(CD_CON_DATE).name Then
                  
                  obj.enabled = False
                  cmdDate(obj.Index).enabled = False
               End If
            End If

         Next obj
         txtDocNo.Locked = False
         mskDate(CD_RECEIPT_DATE_TO).enabled = True
         mskDate(CD_DOC_DATE).enabled = True
         cmdDate(CD_RECEIPT_DATE_TO).enabled = True
         cmdDate(CD_DOC_DATE).enabled = True
         cmdConNo.enabled = True
         cmdDocNo.enabled = False
         cmdRent.enabled = True
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.name = txtRemark.name Or obj.name = txtRent_idNew.name Or _
                  obj.name = txtCostTo.name Then
                  obj.enabled = True
                  obj.Locked = False
               End If
            End If
            
            If TypeOf obj Is MaskEdBox Then
               If obj.name = mskDate(CD_CON_DATE).name Then
                  obj.enabled = True
                  cmdDate(obj.Index).enabled = False
                  obj.enabled = False
               End If
            End If

         Next obj
         txtDocNo.Locked = True
         mskDate(CD_RECEIPT_DATE_TO).enabled = True
         mskDate(CD_DOC_DATE).enabled = True
         cmdDate(CD_RECEIPT_DATE_TO).enabled = True
         cmdDate(CD_DOC_DATE).enabled = True
         cmdConNo.enabled = True
         cmdDocNo.enabled = False
         cmdAdj.enabled = False
         cmdCancelSend.enabled = False
         cmdRent.enabled = True
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.name = txtRemark.name Or obj.name = txtRent_idNew.name Or _
                  obj.name = txtCostTo.name Then
                  obj.enabled = True
                  obj.Locked = True
               End If
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               cmdDate(obj.Index).enabled = False
               obj.enabled = False
            End If

         Next obj
         txtDocNo.Locked = False
         cmdDocNo.enabled = True And cBoolTag(cmdDocNo.tag)
         cmdConNo.enabled = False
         cmdRent.enabled = False

   End Select
   Call chkStatus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function AddVar(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
AddVar = False
Dim sEQ_CON_ID As String
Dim sDOC_NO As String
Dim sDOC_DATE As String
Dim sBUDGET_EQUIP_TYPE As String
Dim sEqTypeCode As String
Dim sRentGroupCodeFr As String
Dim sRentGroupCodeTo As String
Dim sRECEIPT_DATE_FROM As String
Dim sRECEIPT_DATE_TO As String
Dim sECO_LIFE_DOH_FROM As String
Dim sECO_LIFE_DOH_TO As String
Dim sCost_From As String
Dim sCost_To As String
Dim sDOC_STATUS As String
Dim sREMARK As String
Dim sUSER_NAME As String
   
      sEQ_CON_ID = Trim$(mConId)
      sDOC_NO = Trim$(txtDocNo.Text)
      sDOC_DATE = DateDMY2YMD(Trim$(mskDate(CD_DOC_DATE)))
      sBUDGET_EQUIP_TYPE = BUDGET_EQUIP_TYPE
      
      sEqTypeCode = Trim$(txtEng_id.Text)
      sRentGroupCodeFr = Trim$(txtRent_idOld.Text)
      sRentGroupCodeTo = Trim$(txtRent_idNew.Text)
      
      sRECEIPT_DATE_FROM = DateDMY2YMD(Trim$(mskDate(CD_RECEIPT_DATE_FROM)))
      sRECEIPT_DATE_TO = Trim$(mskDate(CD_RECEIPT_DATE_TO))
      
      If gCurrBudgetType = gBudgetType.Gov_Code Then
         sECO_LIFE_DOH_FROM = Format_Number(Trim$(txtEcoLiftMofFrom.Text), 0, False)
         sECO_LIFE_DOH_TO = Trim$(txtEcoLiftMofTo.Text)
      Else
         sECO_LIFE_DOH_FROM = Format_Number(Trim$(txtEcoLiftDohFrom.Text), 0, False)
         sECO_LIFE_DOH_TO = Trim$(txtEcoLiftDohTo.Text)
      End If
      
      sCost_From = Format_Number(Trim$(txtCostFrom.Text), 2, False)
      sCost_To = Format_Number(Trim$(txtCostTo.Text), 2, False)
      If sCost_To <= 0 Then sCost_To = ""
      sREMARK = Trim$(txtRemark.Text)
      sUSER_NAME = Trim$(gUserName)
      
      If sRECEIPT_DATE_TO <> gConstMskDate Then
         sRECEIPT_DATE_TO = DateDMY2YMD(sRECEIPT_DATE_TO)
      Else
         sRECEIPT_DATE_TO = ""
      End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_EQ_CON_ID", mADJID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_ID", sEQ_CON_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", mDocStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", sBUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE_FR", sRentGroupCodeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE_TO", sRentGroupCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE_FROM", sRECEIPT_DATE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE_TO", sRECEIPT_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_DOH_FROM", sECO_LIFE_DOH_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ECO_LIFE_DOH_TO", sECO_LIFE_DOH_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COST_FROM", sCost_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COST_TO", sCost_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   
AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

InsertData = False

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_InsAdjEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")

   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "DOC_NO") > 0 Then
         If txtDocNo.enabled Then txtDocNo.SetFocus
      End If
   End If

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   
InsertData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pMsg As String
UpdateData = False

   pSASD = gSaSc.SASDAlloc

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_UpdAdjEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode, , pMsg) Then
   If pMsg <> "" Then
         mLock.UnlockUI
         If InStr(pMsg, "DOC_NO") > 0 Then
            If txtDocNo.enabled Then txtDocNo.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
UpdateData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
   
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่จัดทำ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(mskDate(CD_DOC_DATE).Text, True, , "วันที่จัดทำ") Then
      mLock.UnlockUI
      If mskDate(CD_DOC_DATE).enabled Then mskDate(CD_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mConId = "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "อ้างอิงสัญญา/หนังสืออนุมัติเลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdConNo.enabled Then cmdConNo.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   
   If Trim$(txtConNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อ้างอิงสัญญา/หนังสืออนุมัติเลขที่", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtConNo.enabled Then txtConNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRent_nameNew.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label13.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRent_idNew.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtRent_nameNew.Text) <> Trim$(txtRent_nameOld.Text) Then
      ValidateData = True
   End If

'   If Not ValidateDateFromTo(mskDate(CD_RECEIPT_DATE_FROM), mskDate(CD_RECEIPT_DATE_TO), "วันที่ตรวจรับ", "วันที่ตรวจรับ (=>) ", False) Then
'       mLock.UnlockUI
'      If mskDate(CD_RECEIPT_DATE_TO).enabled Then mskDate(CD_RECEIPT_DATE_TO).SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
'   If mskDate(0).Text = mskDate(1).Text Then
'      Call GetResMsg(0, "ไม่สามารถบันทึกได้ เนื่องจาก วันที่ตรวจรับ ไม่เปลี่ยนแปลง", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If mskDate(1).enabled Then mskDate(1).SetFocus
'      GoTo BEFORE_EXIT
'      ValidateData = False
'   Else
'      ValidateData = True
'      GoTo BEFORE_EXIT
'   End If

   If Not Validate_Date(mskDate(1).Text, True, , "วันที่ตรวจรับ") Then
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   If mskDate(0).Text <> mskDate(1).Text Then
      ValidateData = True
   End If
   
   If Trim$(txtEcoLiftDohTo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อายุการใช้งาน(ปี)", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEcoLiftDohTo.enabled Then txtEcoLiftDohTo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtEcoLiftDohFrom.Text <> txtEcoLiftDohTo.Text Then
      ValidateData = True
   End If
   
   If Trim$(txtCostTo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ราคาต่อหน่วย", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCostTo.enabled Then txtCostTo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtCostFrom.Text <> txtCostTo.Text Then
      ValidateData = True
   End If
   
   If ValidateData = False Then
      Call GetResMsg(0, "ไม่สามารถบันทึกได้ เนื่องจาก ข้อมูลการได้มาไม่มีการเปลี่ยนแปลง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set frmEMSS156 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtConNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtConNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtConNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCostTo_Click()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCostTo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCostTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    If iMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearDataNonHeader
   Call chkStatus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
 
 If KeyAscii <> 13 Then GoTo BEFORE_EXIT
 If Not CheckKeyPress_Permission(cmdDocNo.tag, KeyAscii) Then GoTo BEFORE_EXIT
 If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
 If Trim$(txtDocNo.Text) = "" Then GoTo BEFORE_EXIT
 If Not LoadDataAdj(CONST_SERVICE_OPTION_ENTER) Then GoTo BEFORE_EXIT
   
 iMode = Ready
 Call SetMode(Me, iMode)
 Call SetButton(iMode)
 Call chkStatus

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
Private Function LoadDataAdj(serviceOption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sDocNo As String
Dim tmpDate As String
LoadDataAdj = False
   sDocNo = Trim(txtDocNo.Text)
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_EQ_CON_ID", mADJID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
 
   If Not CallService(gSaSc, "E1_GetAdjEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , " เลขที่จัดทำ") Then GoTo BEFORE_EXIT
   
   mADJID = gSaSc.SASDGetValue(rcode, "ADJ_EQ_CON_ID")
   txtDocNo.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   mskDate(CD_DOC_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   txtConNo.Text = gSaSc.SASDGetValue(rcode, "EQ_CON_NO")
   mConId = gSaSc.SASDGetValue(rcode, "EQ_CON_ID")
   mskDate(CD_CON_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "EQ_CON_DATE"))
   txtRecieptOrder.Text = gSaSc.SASDGetValue(rcode, "RECEIPT_ORDER")
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "REMARK")
   txtEng_id.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_CODE")
   txtEng_name.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   txtCap_id.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_CODE")
   txtCap_name.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME")
   txtMake_id.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_CODE")
   txtMake_name.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   txtModel_id.Text = gSaSc.SASDGetValue(rcode, "EQ_MODEL_CODE")
   txtModel_name.Text = gSaSc.SASDGetValue(rcode, "EQ_MODEL_NAME")
   txtRent_idOld.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_CODE_FR")
   txtRent_nameOld.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME_FR")
   txtRent_idNew.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_CODE_TO")
   txtRent_nameNew.Text = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME_TO")
   mskDate(CD_RECEIPT_DATE_FROM).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "RECEIPT_DATE_FROM"))
   tmpDate = gSaSc.SASDGetValue(rcode, "RECEIPT_DATE_TO")
   If tmpDate <> "" Then mskDate(CD_RECEIPT_DATE_TO).Text = ThaiDate(tmpDate)
   txtEcoLiftDohFrom.Text = Format_Number(gSaSc.SASDGetValue(rcode, "ECO_LIFE_DOH_FROM"), 0, False)
   txtEcoLiftDohTo.Text = gSaSc.SASDGetValue(rcode, "ECO_LIFE_DOH_TO")
   txtEcoLiftMofFrom.Text = Format_Number(gSaSc.SASDGetValue(rcode, "ECO_LIFE_MOF_FR"), 0, False)
   txtEcoLiftMofTo.Text = gSaSc.SASDGetValue(rcode, "ECO_LIFE_MOF_TO")
   txtCostFrom.Text = Format_Number(gSaSc.SASDGetValue(rcode, "COST_FROM"))
   If gSaSc.SASDGetValue(rcode, "COST_TO") <> "" Then
      txtCostTo.Text = Format_Number(gSaSc.SASDGetValue(rcode, "COST_TO"))
   Else
      txtCostTo.Text = ""
   End If
   mDocStatus = gSaSc.SASDGetValue(rcode, "DOC_STATUS")
   mUpdateEquipConFlag = gSaSc.SASDGetValue(rcode, "UPDATE_EQUIP_CON_FLAG")
   txtCreate.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreate_Date.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdate.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdate_Date.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   txtCount.Text = Format_Number(gSaSc.SASDGetValue(rcode, "QUANTITY"), 0)
   mADJYYYYMM = gSaSc.SASDGetValue(rcode, "ADJ_YYYYMM")
 LoadDataAdj = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataAdj")
   Err.Raise gErrhandler.LastErrNo, "LoadDataAdj", gErrhandler.LastErrMsg
End Function

Private Sub chkStatus()
On Error GoTo ErrHandle
   Dim month As String
   Dim YEAR As String
    
   Select Case mDocStatus
      Case "C":
               If mADJYYYYMM <> "" Then
                  month = Mid$(mADJYYYYMM, 5, 2)
                  YEAR = Mid$(mADJYYYYMM, 1, 4)
               End If
               cmdAdj.enabled = False
               cmdAdj.Visible = False
               cmdCancelSend.Visible = False
               cmdCancelSend.enabled = False
               If val(month) > 0 Then
                  lblStatus.Caption = ADJ_STATUS_C & " (" & LongMonthTH(val(month)) & "  " & YEAR & ")"
               Else
                  lblStatus.Caption = ADJ_STATUS_C
               End If
               
      Case "S":
               cmdCancelSend.Visible = True And (iMode = Ready) And gAccImplementFlag
               cmdCancelSend.enabled = True And (iMode = Ready) And cBoolTag(cmdCancelSend.tag) And gAccImplementFlag
               
               cmdAdj.enabled = False
               cmdAdj.Visible = False
               lblStatus.Caption = ADJ_STATUS_S
      Case "O":
               cmdCancelSend.Visible = False
               cmdCancelSend.enabled = False

               cmdAdj.enabled = True And (iMode = Ready) And cBoolTag(cmdAdj.tag)
               cmdAdj.Visible = True And (iMode = Ready)
               lblStatus.Caption = ADJ_STATUS_O
               If (mUpdateEquipConFlag = "Y") Then
                  cmdAdj.Caption = "ยืนยันแก้ไขข้อมูลสัญญา"
               Else
                  If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
                     cmdAdj.Caption = "ยืนยันปรับปรุงค่าเสื่อมราคา"
                  Else
                     cmdAdj.Caption = "ส่งข้อมูลปรับปรุงค่าเสื่อมราคา"
                  End If
               End If
      Case "N":
               cmdCancelSend.Visible = False
               cmdCancelSend.enabled = False
               cmdAdj.enabled = False
               cmdAdj.Visible = False
               lblStatus.Caption = ADJ_STATUS_N
      Case "U":
               cmdAdj.enabled = False
               cmdAdj.Visible = False
               cmdCancelSend.Visible = False
               cmdCancelSend.enabled = False
               lblStatus.Caption = ADJ_STATUS_U
      Case Else:
               cmdCancelSend.Visible = False
               cmdCancelSend.enabled = False
               cmdAdj.enabled = False
               cmdAdj.Visible = False
               
               lblStatus.Caption = ""
               GoTo BEFORE_EXIT
      GoTo BEFORE_EXIT
   End Select
   lblStatus.Caption = "สถานะ : " & lblStatus.Caption
   
   If mDocStatus = "S" Or mDocStatus = "C" Or mDocStatus = "U" Then
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEcoLiftDohTo_Click()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEcoLiftDohTo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEcoLiftDohTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRecieptOrder_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRecieptOrder)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRecieptOrder_GotFocus")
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

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
DeleteData = False

   

   pSASD = gSaSc.SASDAlloc

   If mADJID = "" Then GoTo BEFORE_EXIT
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_EQ_CON_ID", mADJID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_DelAdjEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
Private Function CancelAdj() As Boolean
On Error GoTo ErrHandle
CancelAdj = False
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

   pSASD = gSaSc.SASDAlloc
   If mADJID = "" Then GoTo BEFORE_EXIT
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_EQ_CON_ID", mADJID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "O") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_SendAdjEquipConToAcc", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
CancelAdj = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CancelAdj")
   Err.Raise gErrhandler.LastErrNo, "CancelAdj", gErrhandler.LastErrMsg
End Function
Private Function ConfirmAdj() As Boolean
On Error GoTo ErrHandle
ConfirmAdj = False
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim serviceOption As String

   pSASD = gSaSc.SASDAlloc
   If mADJID = "" Then GoTo BEFORE_EXIT
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If (mUpdateEquipConFlag = "Y") Then
      serviceOption = "U"
   Else
      If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
         serviceOption = "1"
      Else
         serviceOption = "3"
      End If
   End If

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADJ_EQ_CON_ID", mADJID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_ConFAdjEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
ConfirmAdj = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmAdj")
   Err.Raise gErrhandler.LastErrNo, "ConfirmAdj", gErrhandler.LastErrMsg
End Function
Private Function SearchClick()
On Error GoTo ErrHandle


   Dim frm As frmEMSS156_1

   Set frm = New frmEMSS156_1
      
   frm.Show vbModal
      
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   mADJID = frm.ADJ_ID
   
   If Not LoadDataAdj(CONST_SERVICE_OPTION_SEARCH) Then GoTo BEFORE_EXIT

   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call chkStatus
   
BEFORE_EXIT:
   Unload frm
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Function
Private Sub txtRent_idNew_Change()
On Error GoTo ErrHandle
   txtRent_nameNew.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_idNew_Change")
   Err.Raise gErrhandler.LastErrNo, "txtEng_id_Change", gErrhandler.LastErrMsg
End Sub
Private Sub txtRent_idNew_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim name As String

   If KeyCode = vbKeyReturn Then
      If txtEng_name.Text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, Label1(8).Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

      If Trim$(txtRent_idNew.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, Label13.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataRent_id(txtEng_id.Text, txtRent_idNew.Text, Label13.Caption, name) Then
         mLock.UnlockUI: If txtRent_idNew.enabled Then txtRent_idNew.SetFocus
         GoTo BEFORE_EXIT
      End If
      txtRent_nameNew.Text = name
   Else
      txtRent_nameNew.Text = ""
      txtEcoLiftDohTo.Text = ""
      txtEcoLiftMofTo.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_idNew_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Public Function LoadDataRent_id(ByRef ENG_ID As String, ByRef Rent_group As String, _
                                 ByRef sDatail As String, ByRef Rent_name As String, _
                                 Optional isIncludeStatus_Yes As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sEng_id As String
Dim sRent_group As String
Dim sStatus As String
Dim sOk As String

   LoadDataRent_id = False

   Rent_name = ""

   sEng_id = Trim$(ENG_ID)
   sRent_group = Trim$(Rent_group)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRent_group) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , sDatail) Then GoTo BEFORE_EXIT

   'Output Data
   If isIncludeStatus_Yes Then
      If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
         Call GetResMsg(0, "ข้อมูลกลุ่มค่าเช่าไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลกลุ่มค่าเช่าเป็นสถานะยกเลิกใช้งาน" _
                         , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   Rent_name = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME") 'รายละเอียด
   txtEcoLiftDohTo.Text = gSaSc.SASDGetValue(rcode, "ECO_LIFE_DOH")
   txtEcoLiftMofTo.Text = gSaSc.SASDGetValue(rcode, "ECO_LIFE_MOF")

   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function
